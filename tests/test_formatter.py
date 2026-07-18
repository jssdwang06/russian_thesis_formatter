import tempfile
import unittest
from pathlib import Path

from docx import Document
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Pt

from formatter import format_thesis


class FormatterTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)

    def tearDown(self):
        self.temp_dir.cleanup()

    def create_sample(self, path: Path) -> None:
        document = Document()
        document.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ")
        document.add_paragraph("Выполнил: студент группы P0000")
        city = document.add_paragraph("Москва - 2026")
        city.add_run().add_break(WD_BREAK.PAGE)

        document.add_paragraph("СОДЕРЖАНИЕ")
        document.add_paragraph("ВВЕДЕНИЕ ........ 3")
        document.add_paragraph("1 Основы ........ 4")
        document.add_paragraph("1.1 Детали ........ 5")
        document.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

        document.add_paragraph("ВВЕДЕНИЕ")
        body = document.add_paragraph("Основной текст исследования.")
        body_run = body.runs[0]
        body_run.bold = True
        body_run.font.name = "Arial"
        body_run.font.size = Pt(20)
        heading = document.add_paragraph("Метод исследования", style="Heading 2")
        heading.runs[0].italic = True
        document.add_paragraph("Таблица 1 - Результаты")
        table = document.add_table(rows=2, cols=2)
        table.cell(0, 0).text = "Показатель"
        table.cell(0, 1).text = "Значение"
        table.cell(1, 0).text = "Точность"
        table.cell(1, 1).text = "95 %"
        document.add_paragraph("Рисунок 1 - Схема")
        document.add_paragraph("СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
        document.add_paragraph("1. Иванов И. И. Название источника.")
        document.add_paragraph("Продолжение библиографического описания.")
        document.add_paragraph("ПРИЛОЖЕНИЕ А")
        document.save(path)

    def test_end_to_end_formatting(self):
        source = self.root / "source.docx"
        output = self.root / "formatted.docx"
        self.create_sample(source)

        report = format_thesis(source, output)

        self.assertTrue(output.is_file())
        self.assertEqual(report.tables, 1)
        self.assertEqual(report.categories["toc_entry_1"], 2)
        self.assertEqual(report.categories["toc_entry_2"], 1)
        self.assertEqual(report.categories["bib_entry"], 1)
        self.assertEqual(report.categories["bib_continuation"], 1)

        result = Document(output)
        styles = {paragraph.text: paragraph.style.name for paragraph in result.paragraphs}
        self.assertEqual(styles["МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ"], "GOST Organization")
        self.assertEqual(styles["Выполнил: студент группы P0000"], "GOST Person")
        self.assertEqual(styles["Москва - 2026"], "GOST CityYear")
        self.assertEqual(styles["ВВЕДЕНИЕ ........ 3"], "GOST TOC 1")
        self.assertEqual(styles["1.1 Детали ........ 5"], "GOST TOC 2")
        self.assertEqual(styles["ВВЕДЕНИЕ"], "GOST Heading 1")
        self.assertEqual(styles["Метод исследования"], "GOST Heading 2")
        self.assertEqual(styles["Продолжение библиографического описания."], "GOST Bibliography")
        self.assertEqual(styles["ПРИЛОЖЕНИЕ А"], "GOST Appendix")

        body = next(p for p in result.paragraphs if p.text == "Основной текст исследования.")
        self.assertTrue(body.runs[0].bold)
        self.assertIsNone(body.runs[0].font.name)
        self.assertIsNone(body.runs[0].font.size)
        heading = next(p for p in result.paragraphs if p.text == "Метод исследования")
        self.assertIsNone(heading.runs[0].italic)

        section = result.sections[0]
        self.assertAlmostEqual(section.left_margin.mm, 30, places=1)
        self.assertAlmostEqual(section.right_margin.mm, 15, places=1)
        self.assertTrue(section.different_first_page_header_footer)
        self.assertIn(" PAGE ", section.footer._element.xml)
        self.assertNotIn(" PAGE ", section.first_page_footer._element.xml)

        table = result.tables[0]
        first_row_properties = table.rows[0]._tr.get_or_add_trPr()
        self.assertIsNotNone(first_row_properties.find(qn("w:tblHeader")))
        self.assertIsNotNone(first_row_properties.find(qn("w:cantSplit")))
        self.assertEqual(table.cell(1, 0).paragraphs[0].style.name, "GOST Table Cell")
        self.assertTrue(table.cell(0, 0).paragraphs[0].runs[0].bold)

    def test_second_format_is_idempotent(self):
        source = self.root / "source.docx"
        first = self.root / "first.docx"
        second = self.root / "second.docx"
        self.create_sample(source)

        format_thesis(source, first)
        report = format_thesis(first, second)

        self.assertEqual(report.created_styles, 0)
        result = Document(second)
        self.assertEqual(result.sections[0].footer._element.xml.count(" PAGE "), 1)
        self.assertEqual(
            [p.text for p in Document(source).paragraphs],
            [p.text for p in result.paragraphs],
        )

    def test_dry_run_does_not_write_output(self):
        source = self.root / "source.docx"
        output = self.root / "missing.docx"
        self.create_sample(source)

        report = format_thesis(source, output, dry_run=True)

        self.assertGreater(report.paragraphs, 0)
        self.assertFalse(output.exists())


if __name__ == "__main__":
    unittest.main()
