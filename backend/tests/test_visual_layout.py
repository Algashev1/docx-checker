# -*- coding: utf-8 -*-
import contextlib
import unittest
from types import SimpleNamespace
from unittest import mock

from app import visual_layout as vl


class FakePage:
    def __init__(self, lines, content_bottom=300.0, width=595.0, height=842.0):
        self._lines = lines
        self._bottom = content_bottom
        self.rect = SimpleNamespace(width=width, height=height)

    def get_text(self, mode="text", sort=False):
        if mode == "blocks":
            return [(50.0, 50.0, 400.0, self._bottom, "\n".join(self._lines))]
        return "\n".join(self._lines)

    def get_drawings(self):
        return []


class FakeDoc:
    def __init__(self, pages):
        self._pages = pages
        self.closed = False

    def __iter__(self):
        return iter(self._pages)

    def __len__(self):
        return len(self._pages)

    def __getitem__(self, idx):
        return self._pages[idx]

    def close(self):
        self.closed = True


def _make_pdf(pages):
    doc = FakeDoc([FakePage(lines, bottom) for lines, bottom in pages])
    patchers = []
    for module_name in ("pymupdf", "fitz"):
        try:
            __import__(module_name)
        except Exception:
            continue
        patchers.append(mock.patch(f"{module_name}.open", return_value=doc))
    stack = contextlib.ExitStack()
    for patcher in patchers:
        stack.enter_context(patcher)
    return doc, stack


class DescribeNextPageTests(unittest.TestCase):
    def test_subsection_start(self):
        label, is_sub = vl._describe_next_page(["2.4 Схемы основных алгоритмов", "Текст"])
        self.assertEqual(label, "подраздел 2.4")
        self.assertTrue(is_sub)

    def test_caption_preferred_over_in_text_mention(self):
        lines = [
            "В таблице 4 перечислены поля.",
            "Таблица 4 – Входные поля",
        ]
        label, is_sub = vl._describe_next_page(lines)
        self.assertEqual(label, "таблица 4")
        self.assertFalse(is_sub)

    def test_table_continuation(self):
        label, _ = vl._describe_next_page(["Продолжение таблицы 2", "Группа"])
        self.assertEqual(label, "продолжение таблицы 2")

    def test_figure_and_listing(self):
        self.assertEqual(vl._describe_next_page(["Рисунок 2 – Схема"])[0], "рисунок 2")
        self.assertEqual(vl._describe_next_page(["Листинг 1 – Код"])[0], "листинг 1")

    def test_unknown_object(self):
        self.assertEqual(vl._describe_next_page(["Обычный текст"])[0], "следующий объект")


class MainRangeTests(unittest.TestCase):
    def test_main_range_between_intro_and_sources(self):
        doc = FakeDoc([
            FakePage(["Титульный лист"]),
            FakePage(["ВВЕДЕНИЕ"]),
            FakePage(["1 Раздел"]),
            FakePage(["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"]),
            FakePage(["ПРИЛОЖЕНИЕ А"]),
        ])
        self.assertEqual(vl._find_main_range(doc), (1, 3))

    def test_toc_entry_is_not_intro(self):
        doc = FakeDoc([
            FakePage(["СОДЕРЖАНИЕ", "ВВЕДЕНИЕ ..... 4"]),
            FakePage(["ВВЕДЕНИЕ"]),
            FakePage(["ЗАКЛЮЧЕНИЕ"]),
            FakePage(["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"]),
        ])
        self.assertEqual(vl._find_main_range(doc), (1, 3))


class AnalyzePdfTests(unittest.TestCase):
    def _parsed(self):
        return [
            {"index": 0, "text": "Титульный лист", "page_number": 1, "style_name": "Normal"},
            {"index": 1, "text": "ВВЕДЕНИЕ", "page_number": 2, "style_name": "Heading 1"},
            {"index": 2, "text": "Первый абзац", "page_number": 2, "style_name": "Normal"},
            {"index": 3, "text": "Второй абзац", "page_number": 3, "style_name": "Normal"},
            {"index": 4, "text": "Рисунок 2 – Схема", "page_number": 4, "style_name": "Normal"},
            {"index": 5, "text": "Продолжение", "page_number": 4, "style_name": "Normal"},
            {"index": 6, "text": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "page_number": 5,
             "style_name": "Heading 1"},
        ]

    def test_large_gap_before_figure_reported_with_anchor(self):
        pages = [
            (["Титульный лист"], 300.0),
            (["ВВЕДЕНИЕ"], 800.0),
            (["Первый абзац"], 842.0 * 0.60),
            (["Рисунок 2 – Схема"], 700.0),
            (["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"], 300.0),
        ]
        doc, patcher = _make_pdf(pages)
        with patcher:
            findings = vl.analyze_pdf("dummy.pdf", self._parsed())
        self.assertTrue(doc.closed)
        self.assertEqual(len(findings), 1)
        f = findings[0]
        self.assertEqual(f["page_number"], 3)
        self.assertEqual(f["paragraph_index"], 3)
        self.assertEqual(f["gap_percent"], 40)
        self.assertIn("рисунок 2", f["message"])
        self.assertIn("40%", f["message"])

    def test_gap_before_new_top_level_section_ignored(self):
        pages = [
            (["ВВЕДЕНИЕ"], 800.0),
            (["1 Раздел", "Текст"], 842.0 * 0.55),
            (["ЗАКЛЮЧЕНИЕ"], 300.0),
            (["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"], 300.0),
        ]
        _, patcher = _make_pdf(pages)
        with patcher:
            findings = vl.analyze_pdf("dummy.pdf", self._parsed())
        self.assertEqual(findings, [])

    def test_gap_before_subsection_reported(self):
        pages = [
            (["ВВЕДЕНИЕ"], 800.0),
            (["Текст"], 842.0 * 0.68),
            (["2.4 Схемы основных алгоритмов"], 300.0),
            (["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"], 300.0),
        ]
        _, patcher = _make_pdf(pages)
        with patcher:
            findings = vl.analyze_pdf("dummy.pdf", self._parsed())
        self.assertEqual(len(findings), 1)
        self.assertIn("подраздел 2.4", findings[0]["message"])
        self.assertIn("разрыв", findings[0]["message"])

    def test_small_gap_ignored(self):
        pages = [
            (["ВВЕДЕНИЕ"], 800.0),
            (["Текст"], 842.0 * 0.90),
            (["Продолжение"], 300.0),
            (["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"], 300.0),
        ]
        _, patcher = _make_pdf(pages)
        with patcher:
            findings = vl.analyze_pdf("dummy.pdf", self._parsed())
        self.assertEqual(findings, [])

    def test_appendix_pages_not_checked(self):
        pages = [
            (["ВВЕДЕНИЕ"], 800.0),
            (["Текст"], 842.0 * 0.55),
            (["Продолжение"], 300.0),
            (["СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"], 300.0),
            (["ПРИЛОЖЕНИЕ А", "Схема"], 842.0 * 0.30),
            (["Продолжение приложения"], 842.0 * 0.30),
            (["Следующая схема"], 300.0),
        ]
        _, patcher = _make_pdf(pages)
        with patcher:
            findings = vl.analyze_pdf("dummy.pdf", self._parsed())
        self.assertEqual([f["page_number"] for f in findings], [2])


if __name__ == "__main__":
    unittest.main()
