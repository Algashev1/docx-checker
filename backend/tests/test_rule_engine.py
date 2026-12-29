"""Regression tests for the formatting rule engine.

Run from the repository root:

    python -m unittest discover -s backend/tests -v
"""

import sys
import unittest
from pathlib import Path

BACKEND = Path(__file__).resolve().parents[1]
if str(BACKEND) not in sys.path:
    sys.path.insert(0, str(BACKEND))

import docx
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from app.docx_format import (
    effective_alignment,
    effective_all_caps,
    effective_first_line_indent,
    effective_page_break_before,
)
from app.docx_parser import parse_paragraphs
from app.rule_engine import run_checks


def make_doc():
    doc = docx.Document()
    section = doc.sections[0]
    section.left_margin = Cm(3)
    section.right_margin = Cm(1.5)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    return doc


def get_or_add_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def make_style(doc, name, *, alignment=None, indent=None, caps=False, page_break=False):
    style = get_or_add_style(doc, name)
    style.base_style = doc.styles["Normal"]
    if alignment is not None:
        style.paragraph_format.alignment = alignment
    if indent is not None:
        style.paragraph_format.first_line_indent = indent
    if caps:
        style.font.all_caps = True
    if page_break:
        style.paragraph_format.page_break_before = True
    return style


def add_body(doc, text):
    p = doc.add_paragraph(text)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.first_line_indent = Cm(1.25)
    p.paragraph_format.line_spacing = 1.5
    for run in p.runs:
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)
    return p


def add_structural(doc, text, *, centered=True, page_break=True):
    p = doc.add_paragraph(text)
    if centered:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if page_break:
        p.paragraph_format.page_break_before = True
    return p


def add_table(doc, rows=2, cols=2, fill=True):
    table = doc.add_table(rows=rows, cols=cols)
    if fill:
        for r, row in enumerate(table.rows):
            for c, cell in enumerate(row.cells):
                cell.text = f"Ячейка {r + 1}.{c + 1}"
    return table


class EngineTestCase(unittest.TestCase):
    def issues(self, doc, *codes):
        issues, _ = run_checks(doc, set(codes), [])
        return issues

    def messages(self, issues):
        return " | ".join(i.message for i in issues)

    def assert_no_issue(self, doc, *codes):
        found = self.issues(doc, *codes)
        self.assertEqual(
            [], found,
            msg=f"expected no issues, got: {self.messages(found)}",
        )

    def assert_issue(self, doc, code, fragment):
        found = self.issues(doc, code)
        text = self.messages(found)
        self.assertIn(fragment, text)


class StyleInheritanceTests(EngineTestCase):
    def test_alignment_and_indent_are_inherited_from_style(self):
        doc = make_doc()
        style = make_style(
            doc, "Test Body",
            alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
            indent=Cm(1.25),
        )
        doc.add_paragraph(
            "Достаточно длинный абзац основного текста для проверки наследования стиля.",
            style=style,
        )
        self.assert_no_issue(doc, "alignment_justify", "paragraph_indent")

    def test_all_caps_is_inherited_from_style(self):
        doc = make_doc()
        style = make_style(
            doc, "Test Structural",
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            caps=True,
            page_break=True,
        )
        doc.add_paragraph("Введение", style=style)
        self.assert_no_issue(doc, "structural_heading_format")

    def test_bold_from_style_is_flagged(self):
        doc = make_doc()
        style = make_style(doc, "Test Bold")
        style.font.bold = True
        doc.add_paragraph("Строка, выделенная полужирным через стиль.", style=style)
        self.assert_issue(doc, "no_bold", "Полужирное")

    def test_page_break_before_is_inherited_from_style(self):
        doc = make_doc()
        style = make_style(doc, "Test Page Break", page_break=True)
        doc.add_paragraph("Первый абзац.")
        doc.add_paragraph("1 Раздел", style=style)
        self.assert_no_issue(doc, "section_new_page")

        parsed = parse_paragraphs(doc)
        self.assertTrue(parsed[1]["starts_new_page"])
        self.assertGreater(parsed[1]["page_number"], parsed[0]["page_number"])

    def test_direct_page_break_before_counts_as_new_page(self):
        doc = make_doc()
        doc.add_paragraph("Первый абзац.")
        p = doc.add_paragraph("1 Раздел")
        p.paragraph_format.page_break_before = True
        self.assert_no_issue(doc, "section_new_page")

    def test_direct_page_break_before_is_parsed(self):
        doc = make_doc()
        doc.add_paragraph("Первый абзац.")
        p = doc.add_paragraph("Второй абзац.")
        p.paragraph_format.page_break_before = True
        parsed = parse_paragraphs(doc)
        self.assertEqual(2, parsed[1]["page_number"])

    def test_effective_helpers_follow_style_chain(self):
        doc = make_doc()
        style = make_style(
            doc, "Test Chain",
            alignment=WD_ALIGN_PARAGRAPH.CENTER,
            indent=Cm(1.25),
            caps=True,
            page_break=True,
        )
        p = doc.add_paragraph("Проверка", style=style)
        self.assertEqual(WD_ALIGN_PARAGRAPH.CENTER, effective_alignment(p))
        self.assertAlmostEqual(1.25, effective_first_line_indent(p).cm, places=2)
        self.assertTrue(effective_all_caps(p))
        self.assertTrue(effective_page_break_before(p))


class SkipZoneTests(EngineTestCase):
    def test_title_page_is_not_treated_as_body(self):
        doc = make_doc()
        doc.add_paragraph("МИНИСТЕРСТВО НАУКИ И ВЫСШЕГО ОБРАЗОВАНИЯ РОССИЙСКОЙ ФЕДЕРАЦИИ")
        add_structural(doc, "ВВЕДЕНИЕ")
        body = doc.add_paragraph("Основной текст отчёта, который должен проверяться по правилам.")
        body.alignment = WD_ALIGN_PARAGRAPH.LEFT
        body.paragraph_format.first_line_indent = Cm(0)

        issues = self.issues(doc, "alignment_justify", "paragraph_indent")
        self.assertEqual(2, len(issues))
        self.assertTrue(all(issue.paragraph_index == 2 for issue in issues))

    def test_toc_entries_are_not_section_headings(self):
        doc = make_doc()
        add_structural(doc, "СОДЕРЖАНИЕ")
        toc = get_or_add_style(doc, "toc 1")
        doc.add_paragraph("1 Анализ предметной области\t5", style=toc)
        doc.add_paragraph("1.1 Подраздел\t6", style=toc)
        self.assert_no_issue(doc, "section_heading_format", "section_new_page")

    def test_bibliography_entries_are_not_section_headings(self):
        doc = make_doc()
        add_structural(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
        doc.add_paragraph("1 Иванов, И.И. Название статьи [Текст].")
        doc.add_paragraph("2 Петров, П.П. Название книги [Текст].")
        self.assert_no_issue(doc, "section_heading_format", "section_new_page")

    def test_russian_toc_style_is_not_treated_as_appendix_start(self):
        doc = make_doc()
        add_structural(doc, "СОДЕРЖАНИЕ")
        toc = get_or_add_style(doc, "Оглавление 1")
        doc.add_paragraph("ПРИЛОЖЕНИЕ А Листинги программы\t31", style=toc)
        add_structural(doc, "ВВЕДЕНИЕ")
        body = doc.add_paragraph("Основной текст отчёта.")
        body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        body.paragraph_format.first_line_indent = Cm(1.25)
        body.paragraph_format.line_spacing = 1.0
        self.assert_issue(doc, "line_spacing", "полуторным")


class StructuralHeadingTests(EngineTestCase):
    def test_definitions_heading_is_checked(self):
        doc = make_doc()
        p = doc.add_paragraph("ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ")
        p.paragraph_format.page_break_before = True
        self.assert_issue(doc, "structural_heading_format", "выровнен по центру")

    def test_appendix_heading_is_checked(self):
        doc = make_doc()
        add_structural(doc, "Приложение А", page_break=True)
        self.assert_issue(doc, "structural_heading_format", "прописными буквами")

    def test_numbered_structural_heading_is_flagged(self):
        doc = make_doc()
        add_structural(doc, "1 ВВЕДЕНИЕ")
        self.assert_issue(doc, "structural_heading_format", "не должен быть пронумерован")

    def test_structural_heading_without_page_break_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Текст перед заголовком.")
        add_structural(doc, "ВВЕДЕНИЕ", page_break=False)
        self.assert_issue(doc, "structural_heading_format", "должен начинаться с новой страницы")


class SectionHeadingTests(EngineTestCase):
    def test_style_indent_is_enough(self):
        doc = make_doc()
        style = make_style(doc, "Test Section", indent=Cm(1.25))
        doc.add_paragraph("1 Анализ предметной области", style=style)
        self.assert_no_issue(doc, "section_heading_format")

    def test_soft_hyphen_in_heading_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("1 Ана\u00adлиз предметной области")
        self.assert_issue(doc, "section_heading_format", "переносов")


class ListTests(EngineTestCase):
    def _item(self, doc, text):
        paragraph = doc.add_paragraph(text)
        paragraph.paragraph_format.first_line_indent = Cm(1.25)
        return paragraph

    def test_single_sentence_list_is_valid(self):
        doc = make_doc()
        doc.add_paragraph("Были рассмотрены следующие подходы:")
        self._item(doc, "- горизонтальное масштабирование;")
        self._item(doc, "- кэширование результатов;")
        self._item(doc, "- оптимизация структуры базы данных.")
        self.assert_no_issue(doc, "list_item_format")

    def test_multi_sentence_list_is_valid(self):
        doc = make_doc()
        doc.add_paragraph("Исследование выполнялось в следующем порядке:")
        self._item(doc, "1) Подготовка исходных данных. Профили нагрузки формировались по журналам.")
        self._item(doc, "2) Проведение экспериментов. Каждый эксперимент повторялся пять раз.")
        self._item(doc, "3) Анализ результатов. Для каждого показателя вычислялись средние значения.")
        self.assert_no_issue(doc, "list_item_format")

    def test_mixed_list_styles_are_not_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Список:")
        self._item(doc, "1) Первый пункт.")
        self._item(doc, "2) второй пункт;")
        found = self.issues(doc, "list_item_format")
        self.assertNotIn("единообразным", self.messages(found))

    def test_numbered_item_with_period_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Список:")
        self._item(doc, "1. Первый пункт;")
        self._item(doc, "2. Второй пункт.")
        self.assert_issue(doc, "list_item_format", "«N)»")

    def test_manual_dash_list_without_indent_is_allowed(self):
        doc = make_doc()
        doc.add_paragraph("Список:")
        doc.add_paragraph("- пункт без отступа;")
        doc.add_paragraph("- последний пункт.")
        self.assert_no_issue(doc, "list_item_format")

    def test_proper_name_at_start_is_allowed(self):
        doc = make_doc()
        doc.add_paragraph("Инструменты:")
        self._item(doc, "- Python - язык программирования;")
        self._item(doc, "- Draw.io - редактор диаграмм.")
        self.assert_no_issue(doc, "list_item_format")


class DashTests(EngineTestCase):
    def test_en_dash_inside_word_is_flagged(self):
        doc = make_doc()
        add_body(doc, "Это информационно–аналитический обзор.")
        self.assert_issue(doc, "dash_usage", "Внутри слова")

    def test_hyphen_inside_word_is_allowed(self):
        doc = make_doc()
        add_body(doc, "Это информационно-аналитический обзор.")
        self.assert_no_issue(doc, "dash_usage")

    def test_en_dash_in_numeric_range_is_allowed(self):
        doc = make_doc()
        add_body(doc, "Диапазон составляет 10–15 значений.")
        self.assert_no_issue(doc, "dash_usage")

    def test_en_dash_in_roman_numeral_range_is_allowed(self):
        doc = make_doc()
        add_body(doc, "При III–IV степени выполняется эндопротезирование.")
        self.assert_no_issue(doc, "dash_usage")

    def test_en_dash_list_marker_is_allowed(self):
        doc = make_doc()
        doc.add_paragraph("Список:")
        first = doc.add_paragraph("– первый пункт;")
        first.paragraph_format.first_line_indent = Cm(1.25)
        last = doc.add_paragraph("– последний пункт.")
        last.paragraph_format.first_line_indent = Cm(1.25)
        self.assert_no_issue(doc, "list_item_format")


class FigureCaptionTests(EngineTestCase):
    def _caption(self, doc, text, *, image_centered=True, reference=True):
        if reference:
            doc.add_paragraph("Значение представлено в соответствии с рисунком 1.")
        image = doc.add_paragraph()
        image.alignment = (
            WD_ALIGN_PARAGRAPH.CENTER if image_centered else WD_ALIGN_PARAGRAPH.LEFT
        )
        image.add_run()._r.append(OxmlElement("w:drawing"))
        caption = doc.add_paragraph(text)
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        return caption

    def test_hyphen_in_caption_is_allowed(self):
        doc = make_doc()
        self._caption(doc, "Рисунок 1 - Архитектура системы")
        self.assert_no_issue(doc, "figure_caption_format")

    def test_en_dash_in_caption_is_allowed(self):
        doc = make_doc()
        self._caption(doc, "Рисунок 1 – Архитектура системы")
        self.assert_no_issue(doc, "figure_caption_format")

    def test_em_dash_in_caption_is_flagged(self):
        doc = make_doc()
        self._caption(doc, "Рисунок 1 — Архитектура системы")
        self.assert_issue(doc, "figure_caption_format", "должны разделяться тире")

    def test_image_must_be_centered(self):
        doc = make_doc()
        self._caption(doc, "Рисунок 1 - Архитектура системы", image_centered=False)
        self.assert_issue(doc, "figure_caption_format", "рисунок должен быть выровнен по центру")

    def test_body_sentence_starting_with_figure_is_not_a_caption(self):
        doc = make_doc()
        doc.add_paragraph("Рисунок 6.1 показывает зависимость времени отклика.")
        self.assert_no_issue(doc, "figure_caption_format")

    def test_listing_caption_line_spacing_is_checked(self):
        doc = make_doc()
        caption = doc.add_paragraph("Листинг 1 – Пример программы")
        caption.alignment = WD_ALIGN_PARAGRAPH.LEFT
        caption.paragraph_format.first_line_indent = Cm(0)
        caption.paragraph_format.line_spacing = 1.0
        self.assert_issue(doc, "line_spacing", "полуторным")


class PageSetupTests(EngineTestCase):
    def test_wrong_margins_in_second_section_are_found(self):
        doc = make_doc()
        second = doc.add_section(WD_SECTION.NEW_PAGE)
        second.left_margin = Cm(2)
        second.right_margin = Cm(2)
        second.top_margin = Cm(1)
        second.bottom_margin = Cm(1)
        found = self.issues(doc, "margins")
        self.assertEqual(4, len(found))
        self.assertIn("секция 2", self.messages(found))

    def test_non_a4_page_is_flagged(self):
        doc = make_doc()
        doc.sections[0].page_width = Cm(21.59)
        doc.sections[0].page_height = Cm(27.94)
        self.assert_issue(doc, "page_size", "А4")

    def test_a4_page_is_accepted(self):
        doc = make_doc()
        self.assert_no_issue(doc, "page_size")


class PageNumberTests(EngineTestCase):
    def _add_page_field(self, paragraph, text="2"):
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), "PAGE")
        run = OxmlElement("w:r")
        text_el = OxmlElement("w:t")
        text_el.text = text
        run.append(text_el)
        fld.append(run)
        paragraph._p.append(fld)

    def test_valid_numbering_passes(self):
        doc = make_doc()
        section = doc.sections[0]
        section.different_first_page_header_footer = True
        self._add_page_field(section.footer.paragraphs[0])
        self.assert_no_issue(doc, "page_number_footer")

    def test_number_on_title_page_is_flagged(self):
        doc = make_doc()
        section = doc.sections[0]
        self._add_page_field(section.footer.paragraphs[0])
        self.assert_issue(doc, "page_number_footer", "титульном листе")

    def test_dot_after_number_is_flagged(self):
        doc = make_doc()
        section = doc.sections[0]
        section.different_first_page_header_footer = True
        paragraph = section.footer.paragraphs[0]
        self._add_page_field(paragraph)
        paragraph.add_run(".")
        self.assert_issue(doc, "page_number_footer", "точкой")

    def test_non_decimal_numbering_is_flagged(self):
        doc = make_doc()
        pg_num = OxmlElement("w:pgNumType")
        pg_num.set(qn("w:fmt"), "upperRoman")
        doc.sections[0]._sectPr.append(pg_num)
        self.assert_issue(doc, "page_number_footer", "арабскими")


class TextColorTests(EngineTestCase):
    def test_red_and_blue_text_are_flagged(self):
        doc = make_doc()
        p = doc.add_paragraph()
        red = p.add_run("Красное пояснение")
        red.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
        blue = p.add_run(" синий пример")
        blue.font.color.rgb = RGBColor(0x00, 0x00, 0xFF)
        found = self.issues(doc, "text_color")
        self.assertEqual(1, len(found))
        self.assertIn("#FF0000", found[0].message)
        self.assertIn("#0000FF", found[0].message)

    def test_black_text_is_accepted(self):
        doc = make_doc()
        p = doc.add_paragraph()
        run = p.add_run("Обычный чёрный текст")
        run.font.color.rgb = RGBColor(0, 0, 0)
        self.assert_no_issue(doc, "text_color")

    def test_near_black_text_is_accepted(self):
        doc = make_doc()
        p = doc.add_paragraph()
        run = p.add_run("Тёмно-серый текст, который воспринимается как чёрный")
        run.font.color.rgb = RGBColor(0x22, 0x22, 0x22)
        self.assert_no_issue(doc, "text_color")

    def test_colored_text_inside_table_is_flagged(self):
        doc = make_doc()
        table = add_table(doc)
        run = table.cell(0, 0).paragraphs[0].runs[0]
        run.font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
        found = self.issues(doc, "text_color")
        self.assertTrue(found)
        self.assertIn("#FF0000", found[0].message)


class FontSizeTests(EngineTestCase):
    def test_thirteen_pt_is_flagged(self):
        doc = make_doc()
        p = doc.add_paragraph("Текст кеглем 13 пунктов для проверки.")
        for run in p.runs:
            run.font.size = Pt(13)
        self.assert_issue(doc, "font_size", "14 пт")

    def test_fourteen_pt_is_accepted(self):
        doc = make_doc()
        add_body(doc, "Текст кеглем 14 пунктов для проверки.")
        self.assert_no_issue(doc, "font_size")

    def test_code_listing_is_not_checked_as_body_text(self):
        doc = make_doc()
        p = doc.add_paragraph("SELECT * FROM users WHERE id = 1;")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.0
        for run in p.runs:
            run.font.name = "Courier New"
            run.font.size = Pt(10)
        self.assert_no_issue(
            doc, "font_name", "font_size", "alignment_justify",
            "paragraph_indent", "line_spacing",
        )

    def test_single_small_character_fragment_is_ignored(self):
        doc = make_doc()
        p = add_body(doc, "Обычный абзац основного текста с одним случайным символом.")
        run = p.add_run("с")
        run.font.name = "Times New Roman"
        run.font.size = Pt(10)
        self.assert_no_issue(doc, "font_size")

    def test_superscript_fragment_is_ignored_by_font_size(self):
        doc = make_doc()
        p = add_body(doc, "Текст со сноской")
        run = p.add_run("2")
        run.font.name = "Times New Roman"
        run.font.size = Pt(10)
        run.font.superscript = True
        self.assert_no_issue(doc, "font_size")

    def test_meaningful_small_fragment_is_flagged(self):
        doc = make_doc()
        p = add_body(doc, "Основной текст.")
        run = p.add_run("фрагмент")
        run.font.name = "Times New Roman"
        run.font.size = Pt(12)
        self.assert_issue(doc, "font_size", "12 пт")

    def test_doc_defaults_font_size_is_used(self):
        doc = make_doc()
        defaults = doc.styles.element.find(qn("w:docDefaults"))
        rpr = defaults.find(qn("w:rPrDefault")).find(qn("w:rPr"))
        for existing in rpr.findall(qn("w:sz")):
            rpr.remove(existing)
        size = OxmlElement("w:sz")
        size.set(qn("w:val"), "28")  # 14 pt
        rpr.append(size)

        doc.add_paragraph("Текст без явно заданного размера шрифта наследует 14 пт.")
        self.assert_no_issue(doc, "font_size")

    def test_times_new_roman_cyr_is_accepted(self):
        doc = make_doc()
        p = doc.add_paragraph("Текст в гарнитуре Times New Roman CYR.")
        for run in p.runs:
            run.font.name = "Times New Roman CYR"
            run.font.size = Pt(14)
        self.assert_no_issue(doc, "font_name")

    def test_center_aligned_paragraph_is_not_checked_for_indent(self):
        doc = make_doc()
        p = doc.add_paragraph("Заголовок или подпись по центру")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        self.assert_no_issue(doc, "paragraph_indent")

    def test_typed_list_item_is_not_double_checked_for_indent(self):
        doc = make_doc()
        doc.add_paragraph("1) пункт списка без отступа;")
        self.assert_no_issue(doc, "paragraph_indent")

    def test_bold_dash_only_is_not_bold_text(self):
        doc = make_doc()
        p = add_body(doc, "Текст ")
        dash = p.add_run("–")
        dash.font.name = "Times New Roman"
        dash.font.size = Pt(14)
        dash.bold = True
        p.add_run(" продолжение текста.")

        self.assert_no_issue(doc, "no_bold")


class TableTests(EngineTestCase):
    def _table_with_caption(self, doc, caption="Таблица 1 - Результаты тестирования", reference=True):
        if reference:
            doc.add_paragraph("Результаты приведены в таблице 1.")
        doc.add_paragraph(caption)
        return add_table(doc)

    def test_valid_table_passes(self):
        doc = make_doc()
        self._table_with_caption(doc)
        self.assert_no_issue(doc, "table_format")

    def test_centered_caption_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        caption = doc.add_paragraph("Таблица 1 - Результаты тестирования")
        caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
        add_table(doc)
        self.assert_issue(doc, "table_format", "по левому краю")

    def test_justified_caption_is_allowed(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        caption = doc.add_paragraph("Таблица 1 - Результаты тестирования")
        caption.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        add_table(doc)
        self.assert_no_issue(doc, "table_format")

    def test_missing_reference_is_flagged(self):
        doc = make_doc()
        self._table_with_caption(doc, reference=False)
        self.assert_issue(doc, "table_format", "нет ссылки")

    def test_empty_cell_is_flagged(self):
        doc = make_doc()
        self._table_with_caption(doc)
        doc.tables[0].cell(1, 1).text = ""
        self.assert_issue(doc, "table_format", "пустых ячеек")

    def test_table_continuation_is_checked(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        doc.add_paragraph("Таблица 1 - Результаты тестирования")
        add_table(doc)
        doc.add_paragraph("Продолжение таблицы 1")
        add_table(doc)
        self.assert_no_issue(doc, "table_format")

    def test_bad_continuation_caption_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        doc.add_paragraph("Таблица 1 - Результаты тестирования")
        add_table(doc)
        doc.add_paragraph("Продолжение таблицы 1. Название таблицы")
        add_table(doc)
        self.assert_issue(doc, "table_format", "строка продолжения")

    def test_table_header_capitalisation_is_checked(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        doc.add_paragraph("Таблица 1 - Результаты тестирования")
        table = add_table(doc)
        table.cell(0, 0).text = "показатель"
        self.assert_issue(doc, "table_format", "заголовки граф")

    def test_table_continuation_header_is_checked(self):
        doc = make_doc()
        doc.add_paragraph("Результаты приведены в таблице 1.")
        doc.add_paragraph("Таблица 1 - Результаты тестирования")
        first = add_table(doc)
        first.cell(0, 0).text = "Показатель"
        first.cell(0, 1).text = "Значение"
        doc.add_paragraph("Продолжение таблицы 1")
        second = add_table(doc)
        second.cell(0, 0).text = "Данные"
        second.cell(0, 1).text = "Ещё данные"
        self.assert_issue(doc, "table_format", "головка не повторена")


class StructuralOrderTests(EngineTestCase):
    def test_correct_order_passes(self):
        doc = make_doc()
        add_structural(doc, "РЕФЕРАТ")
        add_structural(doc, "СОДЕРЖАНИЕ")
        add_structural(doc, "ВВЕДЕНИЕ")
        add_structural(doc, "ЗАКЛЮЧЕНИЕ")
        add_structural(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
        self.assert_no_issue(doc, "structural_order")

    def test_wrong_order_is_flagged(self):
        doc = make_doc()
        add_structural(doc, "ЗАКЛЮЧЕНИЕ")
        add_structural(doc, "ВВЕДЕНИЕ")
        self.assert_issue(doc, "structural_order", "не по порядку")


class EmptySpaceTests(EngineTestCase):
    def test_blank_lines_before_heading_without_page_break_are_flagged(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("")
        doc.add_paragraph("")
        add_structural(doc, "ЗАКЛЮЧЕНИЕ", page_break=False)
        self.assert_issue(doc, "empty_space", "разрывом страницы")

    def test_blank_lines_before_heading_with_page_break_are_allowed(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("")
        doc.add_paragraph("")
        add_structural(doc, "ЗАКЛЮЧЕНИЕ", page_break=True)
        self.assert_no_issue(doc, "empty_space")

    def test_blank_line_in_body_is_flagged(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("Первый абзац текста.")
        doc.add_paragraph("")
        doc.add_paragraph("Второй абзац текста.")
        self.assert_issue(doc, "empty_space", "Пустое пространство")

    def test_blank_line_around_figure_caption_is_allowed(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("Текст перед рисунком.")
        doc.add_paragraph("")
        doc.add_paragraph("Рисунок 1 - Схема системы")
        doc.add_paragraph("")
        doc.add_paragraph("Текст после рисунка.")
        self.assert_no_issue(doc, "empty_space")


class FormulaTests(EngineTestCase):
    def _formula(self, doc, number="(1)", *, omml=True, centered=True):
        paragraph = doc.add_paragraph()
        if centered:
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if omml:
            paragraph._p.append(OxmlElement("m:oMath"))
        run = paragraph.add_run(" " + number)
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)
        return paragraph

    def test_valid_formula_passes(self):
        doc = make_doc()
        doc.add_paragraph("Значение вычисляется по формуле (1).")
        doc.add_paragraph("")
        self._formula(doc)
        doc.add_paragraph("")
        doc.add_paragraph("где t — время, с.")
        self.assert_no_issue(doc, "formula_format")

    def test_formula_must_be_centered(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc, centered=False)
        doc.add_paragraph("")
        self.assert_issue(doc, "formula_format", "выровнена по центру")

    def test_text_formula_needs_equation_editor(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        p = doc.add_paragraph("E = m * c2")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("")
        found = self.issues(doc, "formula_format")
        text = self.messages(found)
        self.assertIn("редакторе формул", text)
        self.assertIn("знаки умножения", text)

    def test_where_colon_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc)
        doc.add_paragraph("")
        doc.add_paragraph("где: t — время, с.")
        self.assert_issue(doc, "formula_format", "двоеточие")

    def test_star_in_symbol_name_is_not_multiplication(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc)
        doc.add_paragraph("")
        doc.add_paragraph("где θ* — выбранные значения параметров.")
        found = self.issues(doc, "formula_format")
        self.assertNotIn("знаки умножения", self.messages(found))

    def test_formula_reference_is_required(self):
        doc = make_doc()
        doc.add_paragraph("")
        self._formula(doc)
        doc.add_paragraph("")
        self.assert_issue(doc, "formula_format", "нет ссылки")

    def test_formula_at_page_start_does_not_need_blank_line(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        paragraph = self._formula(doc)
        paragraph.paragraph_format.page_break_before = True
        doc.add_paragraph("")
        self.assert_no_issue(doc, "formula_format")

    def test_formula_at_page_end_does_not_need_blank_line_after(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc)
        following = doc.add_paragraph("Текст следующей страницы.")
        following.paragraph_format.page_break_before = True
        self.assert_no_issue(doc, "formula_format")

    def test_inline_math_in_explanation_is_not_a_formula(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc)
        doc.add_paragraph("")
        paragraph = doc.add_paragraph("где t — время, с.")
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph._p.append(OxmlElement("m:oMath"))
        self.assert_no_issue(doc, "formula_format")

    def test_where_explanation_after_empty_formula_and_blank_line(self):
        doc = make_doc()
        doc.add_paragraph("Формула приведена ниже.")
        doc.add_paragraph("")
        formula = doc.add_paragraph()
        formula.alignment = WD_ALIGN_PARAGRAPH.CENTER
        formula._p.append(OxmlElement("m:oMath"))
        doc.add_paragraph("")
        doc.add_paragraph("где t — время, с.")
        found = self.issues(doc, "formula_format")
        self.assertNotIn("должны идти после формулы", self.messages(found))

    def test_sql_line_is_not_a_formula(self):
        doc = make_doc()
        add_body(doc, "WHERE word_similarity(tk.tok, d.w) >= 0.6) AS nhit,")
        self.assert_no_issue(doc, "formula_format")

    def test_formula_with_math_tabs_and_number_is_centered(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        paragraph = doc.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        paragraph._p.append(OxmlElement("m:oMath"))
        run = paragraph.add_run("\t\t(1)")
        run.font.name = "Times New Roman"
        run.font.size = Pt(14)
        doc.add_paragraph("")
        self.assert_no_issue(doc, "formula_format")

    def test_formula_numbering_gap_names_missing_numbers(self):
        doc = make_doc()
        doc.add_paragraph("По формуле (1).")
        doc.add_paragraph("")
        self._formula(doc, "(1)")
        doc.add_paragraph("")
        doc.add_paragraph("По формуле (3).")
        doc.add_paragraph("")
        self._formula(doc, "(3)")
        doc.add_paragraph("")
        found = self.issues(doc, "formula_format")
        self.assertIn("пропущены номера формул 2", self.messages(found))

    def test_parenthesized_reference_without_word_formula_is_accepted(self):
        doc = make_doc()
        doc.add_paragraph("Все параметры задаются матрицей (1).")
        doc.add_paragraph("")
        self._formula(doc, "(1)")
        doc.add_paragraph("")
        self.assert_no_issue(doc, "formula_format")


class ReferatTests(EngineTestCase):
    def _referat(self, doc, volume=None, keywords=None, text="Текст реферата."):
        add_structural(doc, "РЕФЕРАТ")
        doc.add_paragraph(volume or (
            "Отчет 32 с., 10 рисунков, 4 таблицы, 15 источников, 1 приложение."
        ))
        kw = doc.add_paragraph(
            "Ключевые слова: " + (
                keywords or "БАЗА ДАННЫХ, НАГРУЗКА, ТЕСТИРОВАНИЕ, ПРОИЗВОДИТЕЛЬНОСТЬ, СТЕНД"
            )
        )
        kw.paragraph_format.first_line_indent = Cm(1.25)
        doc.add_paragraph(text)

    def test_valid_referat_passes(self):
        doc = make_doc()
        self._referat(doc)
        self.assert_no_issue(doc, "referat_format")

    def test_keywords_without_label_are_accepted(self):
        doc = make_doc()
        add_structural(doc, "РЕФЕРАТ")
        doc.add_paragraph("Отчет 32 с., 10 рисунков, 4 таблицы, 15 источников, 1 приложение.")
        kw = doc.add_paragraph(
            "БАЗА ДАННЫХ, НАГРУЗКА, ТЕСТИРОВАНИЕ, ПРОИЗВОДИТЕЛЬНОСТЬ, СТЕНД"
        )
        kw.paragraph_format.first_line_indent = Cm(1.25)
        doc.add_paragraph("Текст реферата.")
        self.assert_no_issue(doc, "referat_format")

    def test_missing_referat_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Текст без реферата.")
        self.assert_issue(doc, "referat_format", "РЕФЕРАТ")

    def test_volume_line_is_required(self):
        doc = make_doc()
        self._referat(doc, volume="Отчет без сведений об объёме.")
        self.assert_issue(doc, "referat_format", "объёме")

    def test_volume_line_without_appendices_is_allowed(self):
        doc = make_doc()
        self._referat(
            doc,
            volume="Отчет 35 с., 8 рисунков, 5 таблиц, 12 источников, без приложения.",
        )
        self.assert_no_issue(doc, "referat_format")

    def test_volume_line_allows_flexible_wording(self):
        doc = make_doc()
        self._referat(
            doc,
            volume="Объём отчёта: 42 страницы, 5 рисунков, 3 таблицы, 14 источников.",
        )
        self.assert_no_issue(doc, "referat_format")

    def test_volume_line_without_dot_after_pages_is_allowed(self):
        doc = make_doc()
        self._referat(
            doc,
            volume="Отчёт: 55 с, 6 рисунков, 2 таблицы, 12 источников, 0 приложений",
        )
        self.assert_no_issue(doc, "referat_format")

    def test_keyword_count_case_and_dot_are_checked(self):
        doc = make_doc()
        self._referat(
            doc,
            keywords="база данных, нагрузка, тестирование, производительность.",
        )
        found = self.issues(doc, "referat_format")
        text = self.messages(found)
        self.assertIn("от 5 до 15", text)
        self.assertIn("прописными", text)
        self.assertIn("точка", text)

    def test_abstract_length_is_limited(self):
        doc = make_doc()
        self._referat(doc, text="Слово " * 200)
        found = self.issues(doc, "referat_format")
        self.assertIn("850", self.messages(found))
        self.assertTrue(any(issue.severity == "warning" for issue in found))
        self.assertTrue(any("принимается с предупреждением" in issue.message for issue in found))

    def test_referat_is_not_listed_in_contents(self):
        doc = make_doc()
        self._referat(doc)
        add_structural(doc, "СОДЕРЖАНИЕ")
        doc.add_paragraph("Реферат\t5")
        self.assert_issue(doc, "referat_format", "не включается в содержание")


class SourceTests(EngineTestCase):
    def _bibliography(self, doc, entries=None, references=None):
        add_structural(doc, "ВВЕДЕНИЕ")
        for ref in (references or ["[1]"]):
            doc.add_paragraph(f"Источник {ref} описывает подход.")
        add_structural(doc, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
        for entry in (entries or [
            "1 Иванов, И.И. Статья [Текст] / И.И. Иванов // Журнал. - 2025. - № 3. - С. 45-56.",
        ]):
            paragraph = doc.add_paragraph(entry)
            paragraph.paragraph_format.first_line_indent = Cm(1.25)

    def test_valid_bibliography_passes(self):
        doc = make_doc()
        self._bibliography(doc)
        self.assert_no_issue(doc, "source_format")

    def test_number_with_dot_is_flagged(self):
        doc = make_doc()
        self._bibliography(doc, entries=[
            "1. Иванов, И.И. Статья [Текст]. - 2025.",
        ])
        self.assert_issue(doc, "source_format", "без точки")

    def test_missing_references_are_reported(self):
        doc = make_doc()
        self._bibliography(doc, references=["Текст без ссылок."])
        self.assert_issue(doc, "source_format", "нет ссылок")

    def test_missing_source_is_reported(self):
        doc = make_doc()
        self._bibliography(doc, references=["[2]"], entries=[
            "1 Иванов, И.И. Статья [Текст]. - 2025.",
        ])
        self.assert_issue(doc, "source_format", "отсутствующие источники")

    def test_reference_order_is_checked(self):
        doc = make_doc()
        self._bibliography(doc, references=["[2]", "[1]"], entries=[
            "1 Иванов, И.И. Статья [Текст]. - 2025.",
            "2 Петров, П.П. Книга [Текст]. - 2024.",
        ])
        self.assert_issue(doc, "source_format", "порядке первого упоминания")

    def test_all_sources_must_not_be_old(self):
        doc = make_doc()
        self._bibliography(doc, entries=[
            "1 Иванов, И.И. Статья [Текст]. - 2010.",
        ])
        self.assert_issue(doc, "source_format", "последние 5 лет")


class AppendixTests(EngineTestCase):
    def _appendix(self, doc, letter="А", title="ЛИСТИНГ ПРОГРАММЫ", reference=True):
        add_structural(doc, "ВВЕДЕНИЕ")
        if reference:
            doc.add_paragraph(f"Код приведён в приложении {letter}.")
        add_structural(doc, f"ПРИЛОЖЕНИЕ {letter}")
        title_paragraph = doc.add_paragraph(title)
        title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    def test_valid_appendix_passes(self):
        doc = make_doc()
        self._appendix(doc)
        self.assert_no_issue(doc, "appendix_format")

    def test_forbidden_letter_is_flagged(self):
        doc = make_doc()
        self._appendix(doc, letter="Ё")
        self.assert_issue(doc, "appendix_format", "не используется")

    def test_appendix_heading_must_be_centered(self):
        doc = make_doc()
        self._appendix(doc)
        doc.paragraphs[-2].alignment = WD_ALIGN_PARAGRAPH.LEFT
        self.assert_issue(doc, "appendix_format", "по центру")

    def test_appendix_reference_is_required(self):
        doc = make_doc()
        self._appendix(doc, reference=False)
        self.assert_issue(doc, "appendix_format", "нет ссылки на приложение")

    def test_table_caption_after_appendix_heading_is_not_the_title(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("Результаты приведены в приложении А.")
        add_structural(doc, "ПРИЛОЖЕНИЕ А")
        doc.add_paragraph("Таблица А.1 - Научные достижения")
        add_table(doc)
        self.assert_no_issue(doc, "appendix_format")

    def test_appendix_order_is_checked(self):
        doc = make_doc()
        add_structural(doc, "ВВЕДЕНИЕ")
        doc.add_paragraph("См. приложение А.")
        add_structural(doc, "ПРИЛОЖЕНИЕ Б")
        doc.add_paragraph("ЛИСТИНГ Б")
        doc.add_paragraph("См. приложение Б.")
        add_structural(doc, "ПРИЛОЖЕНИЕ А")
        doc.add_paragraph("ЛИСТИНГ А")
        self.assert_issue(doc, "appendix_format", "по порядку")


class DefinitionsTests(EngineTestCase):
    def _definitions(self, doc, entries):
        add_structural(doc, "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ")
        for entry in entries:
            doc.add_paragraph(entry)

    def test_valid_definitions_pass(self):
        doc = make_doc()
        self._definitions(doc, ["БД - база данных", "ИС - информационная система"])
        self.assert_no_issue(doc, "definitions_format")

    def test_definitions_are_not_checked_as_body_text(self):
        doc = make_doc()
        self._definitions(doc, ["БД - база данных", "ИС - информационная система"])
        self.assert_no_issue(doc, "alignment_justify")
        self.assert_no_issue(doc, "paragraph_indent")

    def test_alphabetical_order_is_checked(self):
        doc = make_doc()
        self._definitions(doc, ["ИС - информационная система", "БД - база данных"])
        self.assert_issue(doc, "definitions_format", "алфавитном порядке")

    def test_colon_separator_is_flagged(self):
        doc = make_doc()
        self._definitions(doc, ["БД: база данных"])
        self.assert_issue(doc, "definitions_format", "тире")


class TocFieldTests(EngineTestCase):
    def test_hand_typed_contents_are_flagged(self):
        doc = make_doc()
        add_structural(doc, "СОДЕРЖАНИЕ")
        doc.add_paragraph("1 Введение\t3")
        self.assert_issue(doc, "toc_field", "полем TOC")

    def test_toc_field_passes(self):
        doc = make_doc()
        add_structural(doc, "СОДЕРЖАНИЕ")
        p = doc.add_paragraph()
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), ' TOC \\o "1-3" ')
        p._p.append(fld)
        self.assert_no_issue(doc, "toc_field")


class VolumeTests(EngineTestCase):
    def test_short_document_is_flagged(self):
        doc = make_doc()
        doc.add_paragraph("Короткий текст отчёта.")
        self.assert_issue(doc, "document_volume", "25")


class MiscTests(EngineTestCase):
    def test_no_rules_means_no_issues(self):
        doc = make_doc()
        p = doc.add_paragraph("Текст с Arial.")
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in p.runs:
            run.font.name = "Arial"
        self.assert_no_issue(doc)

    def test_table_continuation_line_is_not_body_indent(self):
        doc = make_doc()
        doc.add_paragraph("Продолжение таблицы 1")
        self.assert_no_issue(doc, "paragraph_indent")

    def test_page_exclusions_drop_paragraph_issues(self):
        doc = make_doc()
        add_body(doc, "Первый абзац на первой странице.")
        p = doc.add_paragraph("Второй абзац на второй странице.")
        p.paragraph_format.page_break_before = True
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        issues, _ = run_checks(doc, {"alignment_justify"}, [2])
        self.assertTrue(all(i.page_number != 2 for i in issues))


if __name__ == "__main__":
    unittest.main()
