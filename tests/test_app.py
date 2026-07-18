import io
import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document
from starlette.datastructures import UploadFile

import app as app_module


def make_docx_bytes() -> bytes:
    stream = io.BytesIO()
    document = Document()
    document.add_paragraph("Test document")
    document.save(stream)
    return stream.getvalue()


class ApiTests(unittest.IsolatedAsyncioTestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.upload_dir = self.root / "uploads"
        self.output_dir = self.root / "outputs"
        self.upload_dir.mkdir()
        self.output_dir.mkdir()
        self.patchers = (
            patch.object(app_module, "UPLOAD_DIR", self.upload_dir),
            patch.object(app_module, "OUTPUT_DIR", self.output_dir),
        )
        for patcher in self.patchers:
            patcher.start()

    def tearDown(self):
        for patcher in reversed(self.patchers):
            patcher.stop()
        self.temp_dir.cleanup()

    async def test_valid_upload_and_download(self):
        upload = UploadFile(io.BytesIO(make_docx_bytes()), filename="thesis.DOCX")

        response = await app_module.upload_file(upload, False)
        payload = json.loads(response.body)

        self.assertEqual(response.status_code, 200)
        self.assertTrue(payload["success"])
        self.assertGreater(payload["report"]["paragraphs"], 0)
        self.assertEqual(list(self.upload_dir.iterdir()), [])

        task_id = payload["docx_url"].split("/")[-2]
        download = await app_module.download_file(task_id, "docx")
        self.assertTrue(Path(download.path).is_file())
        self.assertEqual(download.filename, "formatted_thesis.docx")

    async def test_rejects_fake_docx(self):
        upload = UploadFile(io.BytesIO(b"not a zip package"), filename="fake.docx")

        response = await app_module.upload_file(upload, False)

        self.assertEqual(response.status_code, 400)
        self.assertEqual(list(self.upload_dir.iterdir()), [])
        self.assertEqual(list(self.output_dir.iterdir()), [])

    async def test_rejects_oversized_upload(self):
        upload = UploadFile(io.BytesIO(b"PK" + b"x" * 32), filename="large.docx")

        with patch.object(app_module, "MAX_UPLOAD_BYTES", 8):
            response = await app_module.upload_file(upload, False)

        self.assertEqual(response.status_code, 413)
        self.assertEqual(list(self.upload_dir.iterdir()), [])

    def test_filename_sanitization(self):
        self.assertEqual(
            app_module.sanitize_docx_filename('../bad:name.DOCX'),
            "bad_name.docx",
        )
        with self.assertRaises(ValueError):
            app_module.sanitize_docx_filename("paper.pdf")


if __name__ == "__main__":
    unittest.main()
