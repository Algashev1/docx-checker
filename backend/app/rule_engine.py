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
# "ПРИЛОЖЕНИЕ А", "ПРИЛОЖЕНИЕ Б", ... (STO 5.10.6) -- a lettered appendix
# title also counts as a structural element start.
APPENDIX_TITLE_RE = re.compile(r"^ПРИЛОЖЕНИЕ\s+[А-ЯЁ]$")

# Any numbered heading, any depth: "1 ...", "1.2 ...", "1.2.3 ..."
SECTION_HEADING_RE = re.compile(r"^(\d+(\.\d+)*)\s+\S")
# A top-level "раздел" only (no dot in the number) -- per 3.4, only these
# must start on a new page; подразделы/пункты may continue on the same page.
TOP_LEVEL_SECTION_RE = re.compile(r"^(\d+)\s+\S")

# List item detection (STO 4.1.10): numbered items use "N)"/"N.", unnumbered
# items use some leading dash/bullet character. Both forms are matched
# loosely here (correct AND common incorrect variants) so the paragraph is
# still recognised as a list item -- the specific marker character is then
# checked and reported separately.
NUMBERED_ITEM_RE = re.compile(r"^(\d+)([.)])\s*(\S.*)$")
UNNUMBERED_ITEM_RE = re.compile(r"^([-–—•*])\s*(\S.*)$")
# A "new sentence" starting inside a list item's body (after its own
# trailing punctuation is stripped) -- punctuation followed by whitespace
# and a capital letter or digit. Used to flag items that read as more than
# one sentence.
MID_SENTENCE_BOUNDARY_RE = re.compile(r"[.!?]\s+[А-ЯA-ZЁ0-9]")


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
    if stripped_upper in STRUCTURAL_TITLES:
        return True
    return bool(APPENDIX_TITLE_RE.match(stripped_upper))


def _is_new_page_worthy_heading(stripped):
    """
    True if `stripped` is the kind of heading that STO 3.4 requires to
    start on a new page: a top-level "раздел" (not подраздел/пункт), or a
    structural element title (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, ПРИЛОЖЕНИЕ А, ...).
    Used by the empty_space rule to decide whether blank paragraphs / a
    manual page break right before this paragraph are justified.
    """
    if not stripped:
        return False
    if TOP_LEVEL_SECTION_RE.match(stripped):
        return True
    return _looks_like_structural_title(stripped.upper())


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


def _paragraph_has_visual_content(paragraph):
    """
    True if this paragraph contains an inline/floating image, drawing, or
    other embedded graphic object. python-docx's paragraph.text only reads
    <w:t> runs -- a paragraph that's just a picture (no caption text in the
    same paragraph) comes back with empty text, which would otherwise look
    identical to a genuinely blank paragraph to the empty_space rule.
    """
    p_elem = paragraph._p
    for tag in ("w:drawing", "w:pict", "w:object"):
        if p_elem.find(".//" + qn(tag)) is not None:
            return True
    return False


def _is_blank_for_empty_space(paragraph):
    return not paragraph.text.strip() and not _paragraph_has_visual_content(paragraph)


def _build_numbering_map(document):
    """
    Map (numId, ilvl) -> (numFmt, lvlText) by resolving each numId's
    abstractNumId and reading that level's format straight out of
    numbering.xml. This is what lets a *real* Word auto-numbered/bulleted
    list (<w:numPr> on the paragraph, no marker text typed by the user at
    all -- python-docx's paragraph.text omits Word-generated numbers
    entirely) be recognised as a list, instead of only paragraphs where
    the marker was typed as plain text.
    Best-effort: returns {} if the document has no numbering part or
    anything about it is malformed -- callers then just fall back to
    plain-text marker detection for every paragraph.
    """
    mapping = {}
    try:
        root = document.part.numbering_part.element
    except Exception:
        return mapping

    abstract_levels = {}
    for abs_el in root.findall(qn("w:abstractNum")):
        abs_id = abs_el.get(qn("w:abstractNumId"))
        levels = {}
        for lvl_el in abs_el.findall(qn("w:lvl")):
            ilvl = lvl_el.get(qn("w:ilvl"))
            numFmt_el = lvl_el.find(qn("w:numFmt"))
            lvlText_el = lvl_el.find(qn("w:lvlText"))
            if ilvl is None or numFmt_el is None:
                continue
            levels[ilvl] = (
                numFmt_el.get(qn("w:val")),
                (lvlText_el.get(qn("w:val")) if lvlText_el is not None else "") or "",
            )
        abstract_levels[abs_id] = levels

    for num_el in root.findall(qn("w:num")):
        num_id = num_el.get(qn("w:numId"))
        abs_id_el = num_el.find(qn("w:abstractNumId"))
        if abs_id_el is None:
            continue
        levels = abstract_levels.get(abs_id_el.get(qn("w:val")), {})
        for ilvl_str, fmt_info in levels.items():
            try:
                mapping[(int(num_id), int(ilvl_str))] = fmt_info
            except (TypeError, ValueError):
                continue
    return mapping


def _get_numpr(paragraph):
    """(numId, ilvl) if this paragraph is part of a Word auto-numbered /
    bulleted list, else None."""
    pPr = paragraph._p.pPr
    if pPr is None:
        return None
    numPr = pPr.numPr
    if numPr is None or numPr.numId is None:
        return None
    ilvl = numPr.ilvl.val if numPr.ilvl is not None else 0
    return (numPr.numId.val, ilvl)


def _classify_list_item(entry, paragraph, stripped, numbering_map):
    """
    Return (kind, marker, body) if this paragraph looks like a list item,
    else None. kind is "numbered" or "unnumbered"; marker is the delimiter
    actually used (")" / "." for numbered, the dash/bullet char for
    unnumbered, or None if it's a Word auto-list whose exact marker
    glyph couldn't be resolved) -- callers compare it against the
    STO-correct marker. `body` is the item's text with any typed marker
    stripped off (for a Word auto-list, the marker isn't in the text to
    begin with, so `body` is just the paragraph text as-is).
    Headings and structural titles are never treated as list items, even
    if they happen to start with a digit ("1 Заголовок" has no "."/")"
    right after the digit, so it wouldn't match anyway, but stay safe).
    """
    if entry["is_heading"]:
        return None
    if stripped and _looks_like_structural_title(stripped.upper()):
        return None
    if stripped and SECTION_HEADING_RE.match(stripped):
        return None

    numpr = _get_numpr(paragraph)
    if numpr is not None:
        if not stripped:
            return None
        fmt_info = numbering_map.get(numpr)
        if fmt_info:
            num_fmt, lvl_text = fmt_info
            if num_fmt == "decimal":
                marker = ")" if lvl_text.rstrip().endswith(")") else "."
                return ("numbered", marker, stripped)
            if num_fmt == "bullet":
                marker = "-" if lvl_text.strip() == "-" else "•"
                return ("unnumbered", marker, stripped)
            return None  # lowerLetter/upperRoman/... -- not covered here
        # numPr present but format unresolved (unusual/corrupt numbering.xml)
        # -- still run the content checks, just skip the marker check.
        return ("unnumbered", None, stripped)

    if not stripped:
        return None
    m = NUMBERED_ITEM_RE.match(stripped)
    if m:
        return ("numbered", m.group(2), m.group(3))
    m = UNNUMBERED_ITEM_RE.match(stripped)
    if m:
        return ("unnumbered", m.group(1), m.group(2))
    return None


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

    # 11. list_item_format -- STO 4.1.10 (маркер) plus general list-item
    # style conventions: numbered items "N)" (no period), unnumbered items
    # start with a dash "-", each item is one sentence, starts with a
    # lower-case letter (unless a proper noun), and ends with ";" -- except
    # the last item of the list, which ends with ".".
    if enabled("list_item_format"):
        numbering_map = _build_numbering_map(document)
        i = 0
        n = len(parsed)
        while i < n:
            entry = parsed[i]
            paragraph = paragraphs[entry["index"]]
            stripped = paragraph.text.strip()
            item = _classify_list_item(entry, paragraph, stripped, numbering_map)
            if item is None:
                i += 1
                continue

            run = []
            while i < n:
                e2 = parsed[i]
                p2 = paragraphs[e2["index"]]
                s2 = p2.text.strip()
                c2 = _classify_list_item(e2, p2, s2, numbering_map)
                if c2 is None:
                    break
                run.append((e2, s2, c2))
                i += 1

            for j, (e2, s2, (kind, marker, body)) in enumerate(run):
                is_last = j == len(run) - 1
                reasons = []

                if marker is not None:
                    if kind == "numbered":
                        if marker != ")":
                            reasons.append('нумерованный пункт списка должен иметь вид «N)», без точки')
                    elif marker != "-":
                        reasons.append('ненумерованный пункт списка должен начинаться с дефиса «-»')

                body_stripped = body.rstrip()
                first_alpha = next((ch for ch in body_stripped if ch.isalpha()), None)
                if first_alpha and first_alpha.isupper():
                    reasons.append(
                        "предложение в пункте списка должно начинаться с маленькой буквы, "
                        "если это не имя собственное"
                    )

                if is_last:
                    if not body_stripped.endswith("."):
                        reasons.append("последний пункт списка должен заканчиваться точкой")
                elif not body_stripped.endswith(";"):
                    reasons.append("пункт списка должен заканчиваться точкой с запятой")

                core = body_stripped[:-1] if body_stripped and body_stripped[-1] in ".;!?" else body_stripped
                if MID_SENTENCE_BOUNDARY_RE.search(core):
                    reasons.append("пункт списка должен состоять строго из одного предложения")

                if reasons:
                    issues.append(Issue(
                        "list_item_format", "warning",
                        f"Пункт списка «{_excerpt(s2, 60)}»: " + "; ".join(reasons) + ".",
                        paragraph_index=e2["index"], page_number=e2["page_number"],
                        excerpt=_excerpt(s2),
                    ))

    # 12. ai_dash_suspicion -- длинное тире «—» (em dash) редко встречается в
    # текстах, набранных вручную в Word (обычная раскладка не даёт его без
    # автозамены), но регулярно появляется в тексте, сгенерированном
    # нейросетями. Не входит в СТО, это отдельная эвристика.
    if enabled("ai_dash_suspicion"):
        for entry in parsed:
            idx = entry["index"]
            paragraph = paragraphs[idx]
            text = paragraph.text
            count = text.count("—")
            if count:
                issues.append(Issue(
                    "ai_dash_suspicion", "warning",
                    f"Подозрение на использование ИИ: в тексте встречается длинное тире «—» "
                    f"({count} раз) — характерный признак текста, сгенерированного нейросетью.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 13. empty_space -- пустые абзацы и ручные разрывы страниц не должны
    # использоваться, кроме как непосредственно перед началом нового
    # раздела верхнего уровня (не подраздела) или структурного элемента
    # (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ, ПРИЛОЖЕНИЕ и
    # т.п.), которые по 3.4 обязаны начинаться с новой страницы.
    if enabled("empty_space"):
        n = len(parsed)

        def _next_nonblank_text(from_idx):
            j = from_idx
            while j < n and _is_blank_for_empty_space(paragraphs[parsed[j]["index"]]):
                j += 1
            return paragraphs[parsed[j]["index"]].text.strip() if j < n else None

        # Everything before the very first qualifying heading is treated as
        # front matter (title page, "Задание" form, ...) -- STO 5.1
        # conventionally lays these out with blank paragraphs for vertical
        # positioning, so don't flag that. Position-based rather than
        # page-number-based: a blank paragraph that itself *carries* a
        # manual page break is numbered as being on the page *before* the
        # break (the page it pushes content off of), so "page == 1" would
        # wrongly exempt a break that lands on page 2 -- paragraph order is
        # unambiguous either way.
        front_matter_end = next(
            (k for k, e in enumerate(parsed) if _is_new_page_worthy_heading(paragraphs[e["index"]].text.strip())),
            n,
        )

        i = 0
        while i < n:
            entry = parsed[i]
            paragraph = paragraphs[entry["index"]]
            stripped = paragraph.text.strip()

            if _is_blank_for_empty_space(paragraph):
                run_start = i
                while i < n and _is_blank_for_empty_space(paragraphs[parsed[i]["index"]]):
                    i += 1
                if run_start >= front_matter_end and not _is_new_page_worthy_heading(_next_nonblank_text(i) or ""):
                    run_len = i - run_start
                    first_entry = parsed[run_start]
                    issues.append(Issue(
                        "empty_space", "warning",
                        f"Пустое пространство ({run_len} пуст. абзац{'ев' if run_len != 1 else ''}) "
                        "допускается только непосредственно перед началом нового раздела "
                        "(не подраздела) или структурного элемента (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, "
                        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ, ПРИЛОЖЕНИЕ и т.п.).",
                        paragraph_index=first_entry["index"], page_number=first_entry["page_number"],
                        excerpt="",
                    ))
                continue

            if (
                entry["has_page_break_before"]
                and i >= front_matter_end
                and not _is_new_page_worthy_heading(_next_nonblank_text(i + 1) or "")
            ):
                issues.append(Issue(
                    "empty_space", "warning",
                    f"Разрыв страницы после абзаца «{_excerpt(stripped, 60)}» допускается только "
                    "непосредственно перед началом нового раздела (не подраздела) или "
                    "структурного элемента.",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(stripped),
                ))
            i += 1

    # 14. page_number_footer (document-level, best-effort) -- STO 4.2.1:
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
