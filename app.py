from __future__ import annotations

import importlib.util
import logging
import os
import re
import shutil
import subprocess
import time
import uuid
import zipfile
from pathlib import Path
from typing import Literal

from docx.opc.exceptions import PackageNotFoundError
from fastapi import FastAPI, File, Form, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from starlette.concurrency import run_in_threadpool

from formatter import format_thesis

logger = logging.getLogger(__name__)

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
MAX_UPLOAD_MB = max(1, int(os.getenv("MAX_UPLOAD_MB", "25")))
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024
MAX_DOCX_EXPANDED_BYTES = 200 * 1024 * 1024
OUTPUT_TTL_HOURS = max(1, int(os.getenv("OUTPUT_TTL_HOURS", "24")))
CHUNK_SIZE = 1024 * 1024

UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="Russian Thesis Formatter API", version="1.0.0")

default_origins = "http://localhost:5173,http://127.0.0.1:5173"
allowed_origins = [
    origin.strip()
    for origin in os.getenv("FRONTEND_ORIGINS", default_origins).split(",")
    if origin.strip()
]
app.add_middleware(
    CORSMiddleware,
    allow_origins=allowed_origins,
    allow_credentials=False,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type"],
)


class UploadTooLargeError(ValueError):
    pass


class InvalidDocxError(ValueError):
    pass


@app.get("/health", include_in_schema=False)
@app.get("/api/health")
async def health() -> dict[str, object]:
    pdf_backend = _pdf_backend()
    return {
        "status": "ok",
        "pdf_available": pdf_backend is not None,
        "pdf_backend": pdf_backend,
        "max_upload_mb": MAX_UPLOAD_MB,
        "output_ttl_hours": OUTPUT_TTL_HOURS,
    }


@app.post("/upload", include_in_schema=False)
@app.post("/api/upload")
async def upload_file(
    file: UploadFile = File(...),
    generate_pdf: bool = Form(False),
):
    task_id = str(uuid.uuid4())
    input_path = UPLOAD_DIR / f"{task_id}.docx"
    output_path: Path | None = None

    try:
        original_name = sanitize_docx_filename(file.filename)
        safe_stem = Path(original_name).stem
        output_path = OUTPUT_DIR / f"{task_id}__formatted_{safe_stem}.docx"

        _cleanup_expired_outputs()
        await _save_upload(file, input_path)
        _validate_docx_package(input_path)

        report = await run_in_threadpool(format_thesis, input_path, output_path)
        warnings: list[str] = []
        pdf_url: str | None = None

        if generate_pdf:
            pdf_path = output_path.with_suffix(".pdf")
            try:
                await run_in_threadpool(_convert_to_pdf, output_path, pdf_path)
                pdf_url = f"/api/download/{task_id}/pdf"
            except Exception:
                logger.exception("PDF conversion failed")
                warnings.append(
                    "DOCX создан, но PDF не удалось сформировать. "
                    "Установите Microsoft Word или LibreOffice."
                )

        return JSONResponse(
            {
                "success": True,
                "message": "Документ успешно отформатирован",
                "docx_url": f"/api/download/{task_id}/docx",
                "pdf_url": pdf_url,
                "warnings": warnings,
                "report": report.to_dict(),
            }
        )
    except UploadTooLargeError as exc:
        return JSONResponse(status_code=413, content={"error": str(exc)})
    except (InvalidDocxError, ValueError, PackageNotFoundError, zipfile.BadZipFile) as exc:
        return JSONResponse(status_code=400, content={"error": str(exc)})
    except Exception:
        logger.exception("DOCX formatting failed")
        if output_path is not None:
            output_path.unlink(missing_ok=True)
        return JSONResponse(
            status_code=500,
            content={"error": "Не удалось обработать документ. Проверьте файл и повторите попытку."},
        )
    finally:
        await file.close()
        input_path.unlink(missing_ok=True)


@app.get("/api/download/{task_id}/{file_type}")
async def download_file(task_id: str, file_type: Literal["docx", "pdf"]):
    try:
        normalized_task_id = str(uuid.UUID(task_id))
    except ValueError:
        return JSONResponse(status_code=404, content={"error": "Файл не найден"})

    matches = sorted(OUTPUT_DIR.glob(f"{normalized_task_id}__*.{file_type}"))
    if len(matches) != 1 or not matches[0].is_file():
        return JSONResponse(status_code=404, content={"error": "Файл не найден"})

    file_path = matches[0]
    download_name = file_path.name.split("__", 1)[1]
    media_type = (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        if file_type == "docx"
        else "application/pdf"
    )
    return FileResponse(file_path, filename=download_name, media_type=media_type)


@app.get("/download/{filename}", include_in_schema=False)
async def legacy_download_file(filename: str):
    if not re.fullmatch(r"[0-9a-fA-F-]{36}_[^/\\]+\.(?:docx|pdf)", filename):
        return JSONResponse(status_code=404, content={"error": "Файл не найден"})
    file_path = OUTPUT_DIR / filename
    if not file_path.is_file():
        return JSONResponse(status_code=404, content={"error": "Файл не найден"})
    return FileResponse(file_path, filename=filename[37:])


def sanitize_docx_filename(filename: str | None) -> str:
    if not filename:
        raise ValueError("Имя файла отсутствует")

    basename = Path(filename).name
    if not basename.lower().endswith(".docx"):
        raise ValueError("Поддерживаются только файлы .docx")

    stem = basename[:-5]
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem)
    stem = re.sub(r"\s+", " ", stem).strip(" ._")[:100].rstrip(" ._")
    if not stem:
        stem = "document"
    return f"{stem}.docx"


async def _save_upload(upload: UploadFile, destination: Path) -> None:
    total = 0
    signature = b""
    try:
        with destination.open("wb") as output:
            while chunk := await upload.read(CHUNK_SIZE):
                total += len(chunk)
                if total > MAX_UPLOAD_BYTES:
                    raise UploadTooLargeError(
                        f"Файл слишком большой. Максимальный размер: {MAX_UPLOAD_MB} МБ"
                    )
                if len(signature) < 4:
                    signature += chunk[: 4 - len(signature)]
                output.write(chunk)
    except Exception:
        destination.unlink(missing_ok=True)
        raise

    if total == 0:
        destination.unlink(missing_ok=True)
        raise InvalidDocxError("Загружен пустой файл")
    if not signature.startswith(b"PK"):
        destination.unlink(missing_ok=True)
        raise InvalidDocxError("Файл не является корректным документом DOCX")


def _validate_docx_package(path: Path) -> None:
    try:
        with zipfile.ZipFile(path) as archive:
            names = set(archive.namelist())
            if "[Content_Types].xml" not in names or "word/document.xml" not in names:
                raise InvalidDocxError("Файл не является корректным документом DOCX")
            expanded_size = sum(info.file_size for info in archive.infolist())
            if expanded_size > MAX_DOCX_EXPANDED_BYTES:
                raise InvalidDocxError("Распакованный документ превышает допустимый размер")
            bad_member = archive.testzip()
            if bad_member is not None:
                raise InvalidDocxError("Архив DOCX поврежден")
    except zipfile.BadZipFile as exc:
        raise InvalidDocxError("Архив DOCX поврежден") from exc


def _pdf_backend() -> str | None:
    if shutil.which("soffice"):
        return "libreoffice"
    if _microsoft_word_available():
        return "microsoft-word"
    return None


def _microsoft_word_available() -> bool:
    if os.name != "nt" or importlib.util.find_spec("docx2pdf") is None:
        return False
    try:
        import winreg

        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except OSError:
        return False


def _convert_to_pdf(docx_path: Path, pdf_path: Path) -> None:
    backend = _pdf_backend()
    pdf_path.unlink(missing_ok=True)

    if backend == "libreoffice":
        process = subprocess.run(
            [
                shutil.which("soffice") or "soffice",
                "--headless",
                "--convert-to",
                "pdf",
                "--outdir",
                str(pdf_path.parent),
                str(docx_path),
            ],
            check=False,
            capture_output=True,
            timeout=120,
        )
        if process.returncode != 0:
            raise RuntimeError("LibreOffice conversion failed")
    elif backend == "microsoft-word":
        from docx2pdf import convert

        convert(str(docx_path), str(pdf_path))
    else:
        raise RuntimeError("No PDF converter is available")

    if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
        raise RuntimeError("PDF converter did not produce a file")


def _cleanup_expired_outputs() -> None:
    cutoff = time.time() - OUTPUT_TTL_HOURS * 60 * 60
    pattern = re.compile(
        r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}__.+\.(?:docx|pdf)$",
        re.IGNORECASE,
    )
    for path in OUTPUT_DIR.iterdir():
        if path.is_file() and pattern.fullmatch(path.name) and path.stat().st_mtime < cutoff:
            try:
                path.unlink()
            except OSError:
                logger.warning("Could not remove an expired output file")


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(
        "app:app",
        host=os.getenv("HOST", "127.0.0.1"),
        port=int(os.getenv("PORT", "8000")),
        reload=os.getenv("RELOAD", "0") == "1",
    )
