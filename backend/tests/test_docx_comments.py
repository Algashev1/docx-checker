import sys
import unittest
import uuid
import zipfile
from pathlib import Path

BACKEND = Path(__file__).resolve().parents[1]
if str(BACKEND) not in sys.path:
    sys.path.insert(0, str(BACKEND))

import docx
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Pt

from app.docx_comments import build_commented_docx
from app.rule_engine import Issue


class CommentBuilderTests(unittest.TestCase):
    def setUp(self):
        token = uuid.uuid4().hex
        self.source = Path(__file__).parent / f"_comment_source_{token}.docx"
        self.output = Path(__file__).parent / f"_comment_output_{token}.docx"
        self.addCleanup(lambda: self.source.unlink(missing_ok=True))
        self.addCleanup(lambda: self.output.unlink(missing_ok=True))

        document = docx.Document()
        document.add_paragraph("Первый абзац с замечаниями.")
        document.add_paragraph("Второй абзац с одним замечанием.")
        document.add_paragraph("")
        document.save(self.source)

    def _issues(self):
        return [
            Issue("list_item_format", "warning", "Пункт списка оформлен неверно.", 0, 1, ""),
            Issue("font_size", "warning", "Кегль 12 вместо 14.", 0, 1, ""),
            Issue("figure_caption_format", "warning", "Рисунок не по центру.", 1, 1, ""),
            Issue("margins", "error", "Поля страницы неверны.", -1, None, ""),
            Issue("empty_space", "warning", "Пустая строка.", 2, 1, ""),
        ]

    def test_comments_are_added_and_grouped_by_paragraph(self):
        result = build_commented_docx(
            self.source,
            self._issues(),
            self.output,
            rule_names={"list_item_format": "Оформление пунктов списка"},
        )
        self.assertEqual(4, result["comments"])
        self.assertEqual(0, result["skipped"])

        document = docx.Document(self.output)
        comments = list(document.comments)
        self.assertEqual(4, len(comments))
        self.assertIn("Оформление пунктов списка (list_item_format)", comments[0].text)
        self.assertIn("Кегль 12 вместо 14.", comments[0].text)
        self.assertIn("Рисунок не по центру.", comments[1].text)
        self.assertIn("Поля страницы неверны.", comments[2].text)
        self.assertIn("Пустая строка.", comments[3].text)
        self.assertEqual("Проверка оформления", comments[0].author)

    def test_source_document_is_not_modified(self):
        build_commented_docx(self.source, self._issues(), self.output)
        original = docx.Document(self.source)
        self.assertEqual(0, len(list(original.comments)))

    def test_comment_ranges_are_written_to_document_xml(self):
        build_commented_docx(self.source, self._issues(), self.output)
        with zipfile.ZipFile(self.output) as archive:
            self.assertIn("word/comments.xml", archive.namelist())
            xml = archive.read("word/document.xml").decode("utf-8")
        self.assertEqual(4, xml.count("commentRangeStart"))
        self.assertEqual(4, xml.count("commentRangeEnd"))
        self.assertEqual(4, xml.count("commentReference"))

    def test_font_size_comment_highlights_only_wrong_run(self):
        source = Path(self.source)
        document = docx.Document()
        paragraph = document.add_paragraph()
        first = paragraph.add_run("Правильный фрагмент. ")
        first.font.name = "Times New Roman"
        first.font.size = Pt(14)
        wrong = paragraph.add_run("Неверный кегль")
        wrong.font.name = "Times New Roman"
        wrong.font.size = Pt(12)
        last = paragraph.add_run(" снова 14 пт.")
        last.font.name = "Times New Roman"
        last.font.size = Pt(14)
        document.save(source)

        result = build_commented_docx(
            source,
            [Issue(
                "font_size", "warning",
                "Кегль шрифта должен быть 14 пт, обнаружено 12 пт (фрагмент «Неверный кегль»).",
                0, 1, "",
            )],
            self.output,
        )
        self.assertEqual(1, result["comments"])

        checked = docx.Document(self.output)
        runs = checked.paragraphs[0].runs
        self.assertIsNone(runs[0].font.highlight_color)
        self.assertEqual(WD_COLOR_INDEX.YELLOW, runs[1].font.highlight_color)
        self.assertIsNone(runs[2].font.highlight_color)

    def test_font_name_comment_highlights_wrong_run(self):
        document = docx.Document()
        paragraph = document.add_paragraph()
        good = paragraph.add_run("Times. ")
        good.font.name = "Times New Roman"
        good.font.size = Pt(14)
        bad = paragraph.add_run("Arial")
        bad.font.name = "Arial"
        bad.font.size = Pt(14)
        document.save(self.source)

        build_commented_docx(
            self.source,
            [Issue("font_name", "error", "Шрифт должен быть Times New Roman, обнаружено «Arial».", 0, 1, "")],
            self.output,
        )
        checked = docx.Document(self.output)
        runs = checked.paragraphs[0].runs
        self.assertIsNone(runs[0].font.highlight_color)
        self.assertEqual(WD_COLOR_INDEX.RED, runs[1].font.highlight_color)

    def test_blank_paragraph_issue_is_attached_to_first_text_paragraph(self):
        result = build_commented_docx(
            self.source,
            [Issue("empty_space", "warning", "Пустая строка.", 2, 1, "")],
            self.output,
        )
        self.assertEqual(1, result["comments"])
        self.assertEqual(0, result["skipped"])
        checked = docx.Document(self.output)
        self.assertIn("Пустая строка.", list(checked.comments)[0].text)


if __name__ == "__main__":
    unittest.main()
