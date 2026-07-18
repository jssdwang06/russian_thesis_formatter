#!/usr/bin/env python3
"""Format Russian academic DOCX documents with a conservative GOST profile."""

from __future__ import annotations

import argparse
import logging
import re
import sys
from collections import Counter
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Iterable

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt, RGBColor

logger = logging.getLogger(__name__)


@dataclass(frozen=True)
class GostStyleConfig:
    """Formatting values used by the default Russian thesis profile."""

    font_name: str = "Times New Roman"
    font_size_body: int = 14
    font_size_h1: int = 16
    font_size_h2: int = 14
    font_size_h3: int = 14
    line_spacing: float = 1.5
    first_line_indent_cm: float = 1.25
    margin_left_mm: int = 30
    margin_right_mm: int = 15
    margin_top_mm: int = 20
    margin_bottom_mm: int = 20


@dataclass(frozen=True)
class StyleSpec:
    name: str
    size: int
    bold: bool
    alignment: WD_ALIGN_PARAGRAPH
    line_spacing: float
    first_indent_cm: float | None = None
    left_indent_cm: float | None = None
    space_before_pt: int = 0
    space_after_pt: int = 0
    all_caps: bool = False


@dataclass
class FormatReport:
    paragraphs: int = 0
    tables: int = 0
    created_styles: int = 0
    categories: dict[str, int] = field(default_factory=dict)

    def to_dict(self) -> dict[str, object]:
        return asdict(self)


def _style_specs(config: GostStyleConfig) -> tuple[StyleSpec, ...]:
    return (
        StyleSpec(
            "GOST Body",
            config.font_size_body,
            False,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            config.line_spacing,
            config.first_line_indent_cm,
        ),
        StyleSpec(
            "GOST Heading 1",
            config.font_size_h1,
            True,
            WD_ALIGN_PARAGRAPH.CENTER,
            config.line_spacing,
            space_before_pt=18,
            space_after_pt=12,
            all_caps=True,
        ),
        StyleSpec(
            "GOST Heading 2",
            config.font_size_h2,
            True,
            WD_ALIGN_PARAGRAPH.LEFT,
            config.line_spacing,
            config.first_line_indent_cm,
            space_before_pt=12,
            space_after_pt=6,
        ),
        StyleSpec(
            "GOST Heading 3",
            config.font_size_h3,
            True,
            WD_ALIGN_PARAGRAPH.LEFT,
            config.line_spacing,
            config.first_line_indent_cm,
            space_before_pt=6,
            space_after_pt=3,
        ),
        StyleSpec(
            "GOST Organization",
            config.font_size_body,
            True,
            WD_ALIGN_PARAGRAPH.CENTER,
            1.0,
        ),
        StyleSpec(
            "GOST Title",
            config.font_size_h1,
            True,
            WD_ALIGN_PARAGRAPH.CENTER,
            config.line_spacing,
            space_before_pt=18,
            space_after_pt=12,
        ),
        StyleSpec(
            "GOST Person",
            config.font_size_body,
            False,
            WD_ALIGN_PARAGRAPH.RIGHT,
            1.0,
            space_before_pt=3,
            space_after_pt=3,
        ),
        StyleSpec(
            "GOST CityYear",
            config.font_size_body,
            False,
            WD_ALIGN_PARAGRAPH.CENTER,
            1.0,
            space_before_pt=18,
        ),
        StyleSpec(
            "GOST Table Caption",
            12,
            False,
            WD_ALIGN_PARAGRAPH.LEFT,
            1.0,
            space_before_pt=6,
            space_after_pt=6,
        ),
        StyleSpec(
            "GOST Figure Caption",
            12,
            False,
            WD_ALIGN_PARAGRAPH.CENTER,
            1.0,
            space_before_pt=6,
            space_after_pt=12,
        ),
        StyleSpec(
            "GOST Table Cell",
            12,
            False,
            WD_ALIGN_PARAGRAPH.LEFT,
            1.0,
        ),
        StyleSpec(
            "GOST Bibliography",
            12,
            False,
            WD_ALIGN_PARAGRAPH.JUSTIFY,
            config.line_spacing,
            first_indent_cm=-0.75,
            left_indent_cm=0.75,
        ),
        StyleSpec(
            "GOST Appendix",
            config.font_size_h1,
            True,
            WD_ALIGN_PARAGRAPH.CENTER,
            config.line_spacing,
            space_before_pt=18,
            space_after_pt=12,
            all_caps=True,
        ),
        StyleSpec("GOST TOC 1", config.font_size_body, False, WD_ALIGN_PARAGRAPH.LEFT, 1.0),
        StyleSpec(
            "GOST TOC 2",
            config.font_size_body,
            False,
            WD_ALIGN_PARAGRAPH.LEFT,
            1.0,
            left_indent_cm=1.0,
        ),
        StyleSpec(
            "GOST TOC 3",
            config.font_size_body,
            False,
            WD_ALIGN_PARAGRAPH.LEFT,
            1.0,
            left_indent_cm=2.0,
        ),
        StyleSpec("GOST Footnote", 10, False, WD_ALIGN_PARAGRAPH.JUSTIFY, 1.0),
    )


class GostStyleManager:
    def __init__(self, config: GostStyleConfig | None = None):
        self.config = config or GostStyleConfig()
        self.specs = {spec.name: spec for spec in _style_specs(self.config)}

    def inject_styles(self, document) -> int:
        created = 0
        for spec in self.specs.values():
            try:
                style = document.styles[spec.name]
            except KeyError:
                style = document.styles.add_style(spec.name, WD_STYLE_TYPE.PARAGRAPH)
                created += 1

            style.font.name = self.config.font_name
            style.font.size = Pt(spec.size)
            style.font.bold = spec.bold
            style.font.color.rgb = RGBColor(0, 0, 0)
            style.font.all_caps = spec.all_caps

            run_properties = style.element.get_or_add_rPr()
            run_fonts = run_properties.get_or_add_rFonts()
            for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
                run_fonts.set(qn(f"w:{attribute}"), self.config.font_name)

            paragraph_format = style.paragraph_format
            paragraph_format.alignment = spec.alignment
            paragraph_format.line_spacing = spec.line_spacing
            paragraph_format.first_line_indent = (
                Cm(spec.first_indent_cm) if spec.first_indent_cm is not None else None
            )
            paragraph_format.left_indent = (
                Cm(spec.left_indent_cm) if spec.left_indent_cm is not None else None
            )
            paragraph_format.space_before = Pt(spec.space_before_pt)
            paragraph_format.space_after = Pt(spec.space_after_pt)
            paragraph_format.widow_control = True
            if spec.name.startswith("GOST Heading") or spec.name in {
                "GOST Appendix",
                "GOST Table Caption",
                "GOST Figure Caption",
            }:
                paragraph_format.keep_with_next = True

        return created

    def apply(self, paragraph, style_name: str) -> None:
        paragraph.style = style_name
        paragraph_format = paragraph.paragraph_format
        for attribute in (
            "alignment",
            "first_line_indent",
            "left_indent",
            "right_indent",
            "line_spacing",
            "space_before",
            "space_after",
            "keep_with_next",
            "widow_control",
        ):
            setattr(paragraph_format, attribute, None)

        spec = self.specs[style_name]
        normalize_emphasis = spec.bold or spec.all_caps
        for run in _iter_runs(paragraph):
            _clear_direct_font_format(run, normalize_emphasis=normalize_emphasis)


RE_CHAPTER = re.compile(r"^(?:глава|гл\.?)\s*\d+(?:\.\d+)*[\s.:\-]*", re.IGNORECASE)
RE_NUMBERED_HEADING = re.compile(r"^(\d+(?:\.\d+){0,4})[.)]?\s+\S")
RE_PARAGRAPH = re.compile(r"^§\s*\d+", re.IGNORECASE)
RE_TABLE_CAPTION = re.compile(r"^таблица\s+\d+(?:\.\d+)*", re.IGNORECASE)
RE_FIGURE_CAPTION = re.compile(r"^(?:рисунок|рис\.?)\s+\d+(?:\.\d+)*", re.IGNORECASE)
RE_BIB_SECTION = re.compile(
    r"^(?:список\s+(?:использованных\s+)?(?:источников|литературы)|"
    r"библиографическ\w*\s+список|references|bibliography)\s*$",
    re.IGNORECASE,
)
RE_BIB_ENTRY = re.compile(r"^(?:\d+[.)]|\[\d+\])\s*\S")
RE_APPENDIX = re.compile(r"^приложени[ея]\s+[А-ЯA-Zа-яa-z\d]+", re.IGNORECASE)
RE_TOC_TITLE = re.compile(r"^(?:содержание|оглавление|table\s+of\s+contents)\s*$", re.IGNORECASE)
RE_TOC_PAGE = re.compile(r"(?:\.{2,}|…+|\t)\s*\d+\s*$")
RE_CITY_YEAR = re.compile(r"(?:^|\s)(?:г\.\s*)?[А-ЯЁA-Z][А-ЯЁA-Zа-яёa-z .-]*[,\s-]+20\d{2}\s*$")

MAJOR_HEADINGS = {
    "АННОТАЦИЯ",
    "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ",
    "ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    "СПИСОК СОКРАЩЕНИЙ",
}

TITLE_PAGE_KEYWORDS = (
    "министерство",
    "университет",
    "институт",
    "академия",
    "факультет",
    "кафедра",
    "выпускная квалификационная",
    "бакалавр",
    "магистр",
    "диссертация",
    "научный руководитель",
    "выполнил",
    "студент",
    "утверждаю",
)

PERSON_KEYWORDS = (
    "выполнил",
    "выполнила",
    "студент",
    "научный руководитель",
    "научный консультант",
    "консультант",
    "рецензент",
    "нормоконтролер",
    "декан",
    "группы",
    "утверждаю",
)

TITLE_KEYWORDS = (
    "на тему",
    "выпускная квалификационная работа",
    "магистерская диссертация",
    "бакалаврская работа",
    "дипломная работа",
)


class StructureDetector:
    """Classify paragraphs while tracking title, contents, and bibliography state."""

    def __init__(self, paragraphs: Iterable):
        self.paragraphs = list(paragraphs)
        self.in_title_page = self._has_title_page()
        self.in_toc = False
        self.in_bibliography = False
        self.page_starts = self._find_page_starts()

    def _has_title_page(self) -> bool:
        for paragraph in self.paragraphs[:30]:
            text = paragraph.text.strip().lower()
            if any(keyword in text for keyword in TITLE_PAGE_KEYWORDS):
                return True
        return False

    def _find_page_starts(self) -> set[int]:
        starts = {0}
        for index, paragraph in enumerate(self.paragraphs):
            paragraph_properties = paragraph._p.pPr
            if paragraph_properties is not None and paragraph_properties.pageBreakBefore is not None:
                starts.add(index)
            if index + 1 < len(self.paragraphs) and (
                _contains_explicit_page_break(paragraph) or _contains_section_break(paragraph)
            ):
                starts.add(index + 1)
        return starts

    def starts_new_page(self, index: int) -> bool:
        return index in self.page_starts

    def detect(self, paragraph, index: int) -> tuple[str, str] | None:
        text = paragraph.text.strip()

        if index in self.page_starts and index > 0 and self.in_title_page:
            self.in_title_page = False

        if not text:
            return None

        if self.in_title_page and index < 30:
            return self._detect_title_page(text)

        if RE_TOC_TITLE.fullmatch(text):
            self.in_toc = True
            return "GOST Heading 1", "toc_title"

        if self.in_toc:
            toc_result = self._detect_toc_entry(text)
            if toc_result:
                return toc_result
            self.in_toc = False

        if RE_BIB_SECTION.fullmatch(text):
            self.in_bibliography = True
            return "GOST Heading 1", "bib_title"

        if RE_APPENDIX.match(text):
            self.in_bibliography = False
            return "GOST Appendix", "appendix_title"

        if self.in_bibliography:
            category = "bib_entry" if RE_BIB_ENTRY.match(text) else "bib_continuation"
            return "GOST Bibliography", category

        if RE_TABLE_CAPTION.match(text):
            return "GOST Table Caption", "table_caption"
        if RE_FIGURE_CAPTION.match(text):
            return "GOST Figure Caption", "figure_caption"

        existing_level = _existing_heading_level(paragraph)
        if existing_level:
            style_name = f"GOST Heading {min(existing_level, 3)}"
            return style_name, f"heading_{min(existing_level, 3)}"

        if RE_CHAPTER.match(text):
            return "GOST Heading 1", "chapter"

        numbered = RE_NUMBERED_HEADING.match(text)
        if numbered and len(text) <= 180:
            level = min(numbered.group(1).count(".") + 1, 3)
            categories = {1: "chapter_num", 2: "section", 3: "subsection"}
            return f"GOST Heading {level}", categories[level]

        if RE_PARAGRAPH.match(text):
            return "GOST Heading 2", "paragraph"

        normalized = re.sub(r"\s+", " ", text).strip().upper()
        if normalized in MAJOR_HEADINGS or _looks_like_major_heading(text):
            return "GOST Heading 1", "major_heading"

        return "GOST Body", "body"

    def _detect_title_page(self, text: str) -> tuple[str, str]:
        lowered = text.lower()
        if RE_CITY_YEAR.search(text) or re.fullmatch(r"20\d{2}", text):
            return "GOST CityYear", "city_year"
        if any(keyword in lowered for keyword in PERSON_KEYWORDS):
            return "GOST Person", "person_info"
        if any(keyword in lowered for keyword in TITLE_KEYWORDS):
            return "GOST Title", "thesis_title"
        if text.isupper() or any(
            keyword in lowered
            for keyword in ("министерство", "университет", "институт", "академия", "кафедра")
        ):
            return "GOST Organization", "org_name"
        return "GOST Person", "title_other"

    @staticmethod
    def _detect_toc_entry(text: str) -> tuple[str, str] | None:
        if not RE_TOC_PAGE.search(text):
            return None
        numbered = RE_NUMBERED_HEADING.match(text)
        level = min(numbered.group(1).count(".") + 1, 3) if numbered else 1
        return f"GOST TOC {level}", f"toc_entry_{level}"


def format_thesis(
    input_path: str | Path,
    output_path: str | Path,
    dry_run: bool = False,
    config: GostStyleConfig | None = None,
) -> FormatReport:
    input_path = Path(input_path)
    output_path = Path(output_path)
    if not input_path.is_file():
        raise FileNotFoundError(f"Input file does not exist: {input_path}")
    if input_path.suffix.lower() != ".docx":
        raise ValueError("Only .docx input files are supported")

    document = Document(str(input_path))
    style_manager = GostStyleManager(config)
    created_styles = style_manager.inject_styles(document)
    _configure_sections(document, style_manager.config)

    detector = StructureDetector(document.paragraphs)
    category_counts: Counter[str] = Counter()
    paragraph_count = 0

    for index, paragraph in enumerate(document.paragraphs):
        result = detector.detect(paragraph, index)
        if result is None:
            continue

        style_name, category = result
        style_manager.apply(paragraph, style_name)
        paragraph_count += 1
        category_counts[category] += 1

        if category in {
            "chapter",
            "chapter_num",
            "major_heading",
            "toc_title",
            "bib_title",
            "appendix_title",
        } and index > 0:
            if not detector.starts_new_page(index):
                paragraph.paragraph_format.page_break_before = True
            paragraph.paragraph_format.keep_with_next = True

    _format_tables(document, style_manager)
    _configure_page_numbers(document, style_manager.config)

    report = FormatReport(
        paragraphs=paragraph_count,
        tables=len(document.tables),
        created_styles=created_styles,
        categories=dict(sorted(category_counts.items())),
    )

    if not dry_run:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        document.save(str(output_path))
        logger.info("Formatted document: paragraphs=%s tables=%s", paragraph_count, len(document.tables))

    return report


def _configure_sections(document, config: GostStyleConfig) -> None:
    for section in document.sections:
        section.page_width = Mm(210)
        section.page_height = Mm(297)
        section.left_margin = Mm(config.margin_left_mm)
        section.right_margin = Mm(config.margin_right_mm)
        section.top_margin = Mm(config.margin_top_mm)
        section.bottom_margin = Mm(config.margin_bottom_mm)
        section.footer_distance = Mm(10)


def _format_tables(document, style_manager: GostStyleManager) -> None:
    for table in document.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row_index, row in enumerate(table.rows):
            _prevent_row_split(row)
            if row_index == 0:
                _repeat_table_header(row)
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                for paragraph in cell.paragraphs:
                    style_manager.apply(paragraph, "GOST Table Cell")
                    if row_index == 0:
                        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        for run in _iter_runs(paragraph):
                            run.font.bold = True


def _configure_page_numbers(document, config: GostStyleConfig) -> None:
    if not document.sections:
        return

    first_section = document.sections[0]
    first_section.different_first_page_header_footer = True
    first_section.footer.is_linked_to_previous = False
    _replace_footer_with_page_number(first_section.footer, config)
    _clear_footer(first_section.first_page_footer)

    for section in document.sections[1:]:
        section.different_first_page_header_footer = False
        section.footer.is_linked_to_previous = True


def _replace_footer_with_page_number(footer, config: GostStyleConfig) -> None:
    _clear_footer(footer)
    paragraph = footer.add_paragraph()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run()
    run.font.name = config.font_name
    run.font.size = Pt(12)

    for attribute in ("ascii", "hAnsi", "eastAsia", "cs"):
        run._element.get_or_add_rPr().get_or_add_rFonts().set(
            qn(f"w:{attribute}"), config.font_name
        )

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = " PAGE "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    result = OxmlElement("w:t")
    result.text = "1"
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for element in (begin, instruction, separate, result, end):
        run._element.append(element)


def _clear_footer(footer) -> None:
    for paragraph in list(footer.paragraphs):
        paragraph._element.getparent().remove(paragraph._element)


def _iter_runs(paragraph):
    if hasattr(paragraph, "iter_inner_content"):
        for item in paragraph.iter_inner_content():
            if hasattr(item, "runs"):
                yield from item.runs
            else:
                yield item
        return
    yield from paragraph.runs


def _clear_direct_font_format(run, normalize_emphasis: bool = False) -> None:
    run_properties = run._element.rPr
    if run_properties is None:
        return
    tags = ["rFonts", "sz", "szCs", "color"]
    if normalize_emphasis:
        tags.extend(("b", "bCs", "i", "iCs", "caps", "smallCaps"))
    for tag in tags:
        for child in list(run_properties.findall(qn(f"w:{tag}"))):
            run_properties.remove(child)


def _existing_heading_level(paragraph) -> int | None:
    style = paragraph.style
    identifiers = (getattr(style, "style_id", ""), getattr(style, "name", ""))
    for identifier in identifiers:
        match = re.search(r"(?:heading|заголовок)\s*([1-9])", identifier, re.IGNORECASE)
        if match:
            return int(match.group(1))
    return None


def _looks_like_major_heading(text: str) -> bool:
    if len(text) > 100 or text.endswith((".", ";", ",", ":")):
        return False
    letters = [character for character in text if character.isalpha()]
    words = text.split()
    return len(letters) >= 4 and len(words) <= 10 and text == text.upper()


def _contains_explicit_page_break(paragraph) -> bool:
    return bool(paragraph._p.xpath('.//w:br[@w:type="page"]'))


def _contains_section_break(paragraph) -> bool:
    return bool(paragraph._p.xpath("./w:pPr/w:sectPr"))


def _repeat_table_header(row) -> None:
    properties = row._tr.get_or_add_trPr()
    if properties.find(qn("w:tblHeader")) is None:
        header = OxmlElement("w:tblHeader")
        header.set(qn("w:val"), "true")
        properties.append(header)


def _prevent_row_split(row) -> None:
    properties = row._tr.get_or_add_trPr()
    if properties.find(qn("w:cantSplit")) is None:
        properties.append(OxmlElement("w:cantSplit"))


def main() -> None:
    parser = argparse.ArgumentParser(description="Format a Russian academic DOCX document")
    parser.add_argument("input", help="Input .docx file")
    parser.add_argument("-o", "--output", help="Output .docx file")
    parser.add_argument("--dry-run", action="store_true", help="Analyze without writing a file")
    args = parser.parse_args()

    input_path = Path(args.input)
    output_path = (
        Path(args.output)
        if args.output
        else input_path.with_name(f"{input_path.stem}_formatted.docx")
    )
    try:
        report = format_thesis(input_path, output_path, dry_run=args.dry_run)
    except (FileNotFoundError, ValueError) as exc:
        parser.error(str(exc))
        return
    except Exception as exc:
        logger.exception("Formatting failed")
        print(f"Formatting failed: {type(exc).__name__}", file=sys.stderr)
        raise SystemExit(1) from exc

    print(
        f"Formatted paragraphs: {report.paragraphs}; "
        f"tables: {report.tables}; styles created: {report.created_styles}"
    )
    if not args.dry_run:
        print(f"Output: {output_path}")


if __name__ == "__main__":
    main()
