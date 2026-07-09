"""
Rule engine implementing checks against STO 02068410-004-2018 "Общие
требования к учебным текстовым документам" (Самарский университет).
See docx_parser.py for the page-numbering approximation used for
`page_number` on every issue.
"""

import re

from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn

from .docx_parser import parse_paragraphs, compute_page_count, is_heading_style

CM_TOLERANCE = Cm(0.05)
INDENT_TOLERANCE = Cm(0.1)

STRUCTURAL_TITLES = {
    "РЕФЕРАТ",
    "СОДЕРЖАНИЕ",
    "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "ПРИЛОЖЕНИЕ",
}

# Any numbered heading, any depth: "1 ...", "1.2 ...", "1.2.3 ..."
SECTION_HEADING_RE = re.compile(r"^(\d+(\.\d+)*)\s+\S")
# A top-level "раздел" only (no dot in the number) -- per 3.4, only these
# must start on a new page; подразделы/пункты may continue on the same page.
TOP_LEVEL_SECTION_RE = re.compile(r"^(\d+)\s+\S")
NUMBERED_LIST_RE = re.compile(r"^\d+\.\s")


def _excerpt(text, length=120):
    text = (text or "").strip()
    if len(text) <= length:
        return text
    return text[:length].rstrip() + "…"


class Issue:
    def __init__(self, rule_code, severity, message, paragraph_index=-1, page_number=None, excerpt=""):
        self.rule_code = rule_code
        self.severity = severity
        self.message = message
        self.paragraph_index = paragraph_index
        self.page_number = page_number
        self.excerpt = excerpt

    def to_dict(self):
        return {
            "rule_code": self.rule_code,
            "severity": self.severity,
            "message": self.message,
            "paragraph_index": self.paragraph_index,
            "page_number": self.page_number,
            "excerpt": self.excerpt,
        }


def _resolve_run_font_name(run, paragraph, document):
    if run.font.name:
        return run.font.name
    try:
        style = paragraph.style
        while style is not None:
            if style.font.name:
                return style.font.name
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    try:
        normal = document.styles["Normal"]
        if normal.font.name:
            return normal.font.name
    except Exception:
        pass
    return "Calibri"


def _resolve_run_font_size(run, paragraph, document):
    if run.font.size:
        return run.font.size
    try:
        style = paragraph.style
        while style is not None:
            if style.font.size:
                return style.font.size
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    try:
        normal = document.styles["Normal"]
        if normal.font.size:
            return normal.font.size
    except Exception:
        pass
    return Pt(11)


def _resolve_line_spacing(paragraph, document):
    pf = paragraph.paragraph_format
    if pf.line_spacing is not None or pf.line_spacing_rule is not None:
        return pf.line_spacing, pf.line_spacing_rule
    try:
        style = paragraph.style
        while style is not None:
            spf = style.paragraph_format
            if spf is not None and (spf.line_spacing is not None or spf.line_spacing_rule is not None):
                return spf.line_spacing, spf.line_spacing_rule
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    return None, None


def _looks_like_structural_title(stripped_upper):
    return stripped_upper in STRUCTURAL_TITLES


def _is_short_caption_like(text):
    return len(text.strip()) < 15


def _is_skippable_for_body_rules(entry, text):
    """Skip headings / structural titles / short caption-like lines for
    justify / indent style rules (per STO 4.1.2 / 4.1.5)."""
    stripped = text.strip()
    if not stripped:
        return True
    if entry["is_heading"]:
        return True
    if _looks_like_structural_title(stripped.upper()):
        return True
    if SECTION_HEADING_RE.match(stripped):
        return True
    if _is_short_caption_like(stripped):
        return True
    return False


def _starts_new_page(parsed, i):
    entry = parsed[i]
    return (i == 0) or entry["has_page_break_before"] or (
        i > 0 and parsed[i - 1]["page_number"] != entry["page_number"]
    )


def _footer_has_page_field(section):
    footer = section.footer
    try:
        xml = footer._element.xml
    except Exception:
        return False
    if "PAGE" not in xml:
        return False
    if "fldSimple" in xml and "PAGE" in xml:
        return True
    if ("instrText" in xml or "fldChar" in xml) and "PAGE" in xml:
        return True
    return False


def _footer_has_center_paragraph(section):
    footer = section.footer
    try:
        paragraphs = footer.paragraphs
    except Exception:
        return False
    for p in paragraphs:
        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and p.text.strip():
            return True
        # Even if text is empty, tab-stop centered page-number fields are
        # common; still check alignment on any paragraph that has runs.
        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and len(p.runs) > 0:
            return True
    return False


def run_checks(document, enabled_rule_codes, excluded_pages, precomputed_paragraphs=None):
    """
    document: a docx.Document object
    enabled_rule_codes: set of rule codes that are enabled (engine skips disabled ones)
    excluded_pages: list[int] of pages to exclude issues from (document-level
        issues with page_number None are never excluded)
    precomputed_paragraphs: optional list of paragraph dicts (as cached on the
        Document row at upload time, see docx_parser/pdf_pagination) whose
        "page_number" values should be used instead of re-deriving the plain
        page/section-break heuristic here. This is how the more accurate,
        LibreOffice-rendered page numbers (when available) flow into issue
        reporting and page exclusion, instead of only being used in the
        upload-time preview.
    Returns: (issues: list[Issue], parsed_paragraphs: list[dict])
    """
    parsed = parse_paragraphs(document)
    if precomputed_paragraphs and len(precomputed_paragraphs) == len(parsed):
        for entry, precomputed in zip(parsed, precomputed_paragraphs):
            entry["page_number"] = precomputed.get("page_number", entry["page_number"])
    excluded_set = set(excluded_pages or [])
    issues = []

    def enabled(code):
        return code in enabled_rule_codes

    paragraphs = document.paragraphs

    # 1. margins (document-level) -- STO 3.2: слева 30 мм, справа 15 мм,
    # сверху и снизу 20 мм.
    if enabled("margins"):
        section = document.sections[0]
        checks = [
            ("left_margin", section.left_margin, Cm(3), "Левое"),
            ("right_margin", section.right_margin, Cm(1.5), "Правое"),
            ("top_margin", section.top_margin, Cm(2), "Верхнее"),
            ("bottom_margin", section.bottom_margin, Cm(2), "Нижнее"),
        ]
        for attr, actual, expected, label in checks:
            if actual is None:
                continue
            if abs(actual - expected) > CM_TOLERANCE:
                actual_cm = round(actual / Cm(1), 2)
                expected_cm = round(expected / Cm(1), 2)
                issues.append(Issue(
                    "margins", "error",
                    f"{label} поле должно быть {expected_cm} см, обнаружено {actual_cm} см.",
                    paragraph_index=-1, page_number=None, excerpt="",
                ))

    # 2 & 3: font_name / font_size (per paragraph, dedup). STO 3.2: Times New
    # Roman, кегль 12-14 пт (высота знаков не менее 1.8 мм).
    font_name_enabled = enabled("font_name")
    font_size_enabled = enabled("font_size")
    if font_name_enabled or font_size_enabled:
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            if not paragraph.text.strip():
                continue
            flagged_name = False
            flagged_size = False
            for run in paragraph.runs:
                if not run.text.strip():
                    continue
                if font_name_enabled and not flagged_name:
                    name = _resolve_run_font_name(run, paragraph, document)
                    if name and name.strip().lower() != "times new roman":
                        issues.append(Issue(
                            "font_name", "error",
                            f"Шрифт должен быть Times New Roman, обнаружено «{name}».",
                            paragraph_index=idx, page_number=entry["page_number"],
                            excerpt=_excerpt(paragraph.text),
                        ))
                        flagged_name = True
                if font_size_enabled and not flagged_size:
                    size = _resolve_run_font_size(run, paragraph, document)
                    if size is not None:
                        pt = size.pt
                        if pt < 12:
                            issues.append(Issue(
                                "font_size", "error",
                                f"Кегль шрифта должен быть от 12 до 14 пт, обнаружено {pt:g} пт.",
                                paragraph_index=idx, page_number=entry["page_number"],
                                excerpt=_excerpt(paragraph.text),
                            ))
                            flagged_size = True
                        elif pt > 14:
                            issues.append(Issue(
                                "font_size", "warning",
                                f"Кегль шрифта рекомендуется от 12 до 14 пт, обнаружено {pt:g} пт.",
                                paragraph_index=idx, page_number=entry["page_number"],
                                excerpt=_excerpt(paragraph.text),
                            ))
                            flagged_size = True
                if flagged_name and flagged_size:
                    break

    # 4. no_bold -- STO 3.2: "полужирный шрифт не применяется".
    if enabled("no_bold"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            if not text.strip():
                continue
            if any(run.bold for run in paragraph.runs if run.text.strip()):
                issues.append(Issue(
                    "no_bold", "warning",
                    "Полужирное начертание не применяется в тексте учебного документа.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 5. alignment_justify
    if enabled("alignment_justify"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            if _is_skippable_for_body_rules(entry, text):
                continue
            if paragraph.alignment != WD_ALIGN_PARAGRAPH.JUSTIFY:
                issues.append(Issue(
                    "alignment_justify", "warning",
                    "Основной текст должен быть выровнен по ширине страницы.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 6. line_spacing
    if enabled("line_spacing"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            if _is_skippable_for_body_rules(entry, text):
                continue
            spacing, rule = _resolve_line_spacing(paragraph, document)
            if spacing is None and rule is None:
                continue  # ambiguous, skip
            ok = False
            if rule == WD_LINE_SPACING.ONE_POINT_FIVE:
                ok = True
            elif spacing is not None:
                try:
                    if abs(float(spacing) - 1.5) < 0.02:
                        ok = True
                except (TypeError, ValueError):
                    ok = False
            if not ok:
                issues.append(Issue(
                    "line_spacing", "warning",
                    "Межстрочный интервал должен быть полуторным (1.5).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 7. paragraph_indent
    if enabled("paragraph_indent"):
        expected_indent = Cm(1.25)
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            if _is_skippable_for_body_rules(entry, text):
                continue
            indent = paragraph.paragraph_format.first_line_indent
            if indent is None:
                issues.append(Issue(
                    "paragraph_indent", "warning",
                    "Абзацный отступ должен быть 1.25 см (не задан).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))
                continue
            if abs(indent - expected_indent) > INDENT_TOLERANCE:
                actual_cm = round(indent / Cm(1), 2)
                issues.append(Issue(
                    "paragraph_indent", "warning",
                    f"Абзацный отступ должен быть 1.25 см, обнаружено {actual_cm} см.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 8. structural_heading_format -- STO 4.1.2: по центру, без точки в
    # конце, прописными буквами, не подчёркнут; 3.4: с новой страницы.
    if enabled("structural_heading_format"):
        for i, entry in enumerate(parsed):
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            stripped = text.strip()
            if not stripped:
                continue
            upper = stripped.upper()
            if upper not in STRUCTURAL_TITLES:
                continue

            reasons = []
            if paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                reasons.append("должен быть выровнен по центру")
            if stripped.endswith("."):
                reasons.append("не должен содержать точку в конце")
            has_underline = any(run.underline for run in paragraph.runs if run.text.strip())
            if has_underline:
                reasons.append("не должен быть подчёркнут")
            if stripped != upper:
                reasons.append("должен быть напечатан прописными буквами")

            if not _starts_new_page(parsed, i):
                reasons.append("должен начинаться с новой страницы")

            if reasons:
                issues.append(Issue(
                    "structural_heading_format", "warning",
                    f"Заголовок «{stripped}»: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 9. section_heading_format -- STO 4.1.4-4.1.5: начинается с прописной
    # буквы, без точки после номера и в конце, не подчёркнут.
    if enabled("section_heading_format"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            stripped = text.strip()
            m = SECTION_HEADING_RE.match(stripped)
            if not m:
                continue
            reasons = []
            number = m.group(1)
            if stripped[len(number):len(number) + 1] == ".":
                reasons.append("после номера раздела не должно быть точки")
            if stripped.endswith("."):
                reasons.append("не должен заканчиваться точкой")
            has_underline = any(run.underline for run in paragraph.runs if run.text.strip())
            if has_underline:
                reasons.append("не должен быть подчёркнут")
            rest = stripped[len(number):].lstrip(". \t")
            first_alpha = next((ch for ch in rest if ch.isalpha()), None)
            if first_alpha and first_alpha.islower():
                reasons.append("должен начинаться с прописной буквы")
            if reasons:
                issues.append(Issue(
                    "section_heading_format", "warning",
                    f"Заголовок раздела «{_excerpt(stripped, 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 10. section_new_page -- STO 3.4: каждый раздел начинается с новой
    # страницы (только "раздел" верхнего уровня, не подраздел/пункт).
    if enabled("section_new_page"):
        for i, entry in enumerate(parsed):
            idx = entry["index"]
            paragraph = paragraphs[idx]
            stripped = paragraph.text.strip()
            if not TOP_LEVEL_SECTION_RE.match(stripped):
                continue
            if not _starts_new_page(parsed, i):
                issues.append(Issue(
                    "section_new_page", "warning",
                    f"Раздел «{_excerpt(stripped, 60)}» должен начинаться с новой страницы.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

    # 11. list_markers -- STO 4.1.10: тире для маркированных списков,
    # арабские цифры со скобкой (без точки) для нумерованных.
    if enabled("list_markers"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            stripped = text.strip()
            if not stripped:
                continue
            if stripped.startswith("•") or stripped.startswith("*") or stripped.startswith("- "):
                issues.append(Issue(
                    "list_markers", "info",
                    "Для маркированного списка следует использовать тире «–» вместо текущего маркера.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))
            elif NUMBERED_LIST_RE.match(stripped):
                issues.append(Issue(
                    "list_markers", "info",
                    "Для нумерованного списка следует использовать формат «1) пункт» вместо «1. пункт».",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 12. page_number_footer (document-level, best-effort) -- STO 4.2.1:
    # сквозная нумерация арабскими цифрами в середине нижней части листа.
    if enabled("page_number_footer"):
        try:
            section = document.sections[0]
            has_center = _footer_has_center_paragraph(section)
            has_field = _footer_has_page_field(section)
            if not has_center or not has_field:
                problems = []
                if not has_center:
                    problems.append("не найден центрированный абзац в нижнем колонтитуле")
                if not has_field:
                    problems.append("не найдено поле номера страницы (PAGE) в нижнем колонтитуле")
                issues.append(Issue(
                    "page_number_footer", "warning",
                    "Проверьте нумерацию страниц: " + "; ".join(problems) + ".",
                    paragraph_index=-1, page_number=None, excerpt="",
                ))
        except Exception:
            issues.append(Issue(
                "page_number_footer", "warning",
                "Не удалось проверить нумерацию страниц в нижнем колонтитуле (доступ к колонтитулу не удался).",
                paragraph_index=-1, page_number=None, excerpt="",
            ))

    # De-dupe: guard against the exact same finding (rule + paragraph +
    # message) being reported more than once -- e.g. a .docx with repeated/
    # duplicated paragraph elements in its XML (common after certain
    # copy-paste or track-changes operations in Word) would otherwise cause
    # every rule to flag that paragraph once per duplicate.
    seen = set()
    deduped_issues = []
    for iss in issues:
        key = (iss.rule_code, iss.paragraph_index, iss.page_number, iss.message)
        if key in seen:
            continue
        seen.add(key)
        deduped_issues.append(iss)
    issues = deduped_issues

    # Apply page exclusions: drop issues whose page_number is in excluded_set.
    # Document-level issues (page_number is None) are always kept.
    if excluded_set:
        issues = [iss for iss in issues if iss.page_number is None or iss.page_number not in excluded_set]

    return issues, parsed


def run_checks_no_rules():
    """Used for rulesets that currently have zero rules defined (e.g. CUSTOM_STO_DEMO)."""
    return [Issue(
        rule_code="_no_rules",
        severity="info",
        message="Правила пока не заданы, добавьте их в панели администратора.",
        paragraph_index=-1,
        page_number=None,
        excerpt="",
    )]
