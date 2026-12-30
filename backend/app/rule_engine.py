"""
Rule engine implementing checks against STO 02068410-004-2018 "Общие
требования к учебным текстовым документам" (Самарский университет).
See docx_parser.py for the page-numbering approximation used for
`page_number` on every issue.
"""

import datetime
import re

from docx.shared import Cm, Emu, Pt
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from .docx_parser import parse_paragraphs, compute_page_count, is_heading_style
from .docx_format import (
    effective_alignment,
    effective_first_line_indent,
    effective_all_caps,
    effective_bold,
    effective_page_break_before,
    iter_style_chain,
)


def _style_chain_has_numbering(paragraph):
    """True if the paragraph style chain carries list numbering.

    Numbering levels can define their own indentation in numbering.xml, which
    overrides the base style indent; in that case the inherited first-line
    indent is not reliable and should not be flagged.
    """
    try:
        chain = iter_style_chain(paragraph.style)
    except Exception:
        return False
    for style in chain:
        try:
            ppr = style.element.pPr
            if ppr is not None and ppr.find(qn("w:numPr")) is not None:
                return True
        except Exception:
            continue
    return False

CM_TOLERANCE = Cm(0.05)
INDENT_TOLERANCE = Cm(0.1)
EXPECTED_INDENT = Cm(1.25)

STRUCTURAL_TITLES = {
    "РЕФЕРАТ",
    "СОДЕРЖАНИЕ",
    "ОГЛАВЛЕНИЕ",
    "ВВЕДЕНИЕ",
    "ЗАКЛЮЧЕНИЕ",
    "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
    "ПРИЛОЖЕНИЕ",
}
# "ПРИЛОЖЕНИЕ А", "ПРИЛОЖЕНИЕ Б", ... (STO 5.10.6) -- a lettered appendix
# title also counts as a structural element start.
APPENDIX_TITLE_RE = re.compile(r"^ПРИЛОЖЕНИЕ\s+[А-ЯЁ]$")

# A structural title with a section number in front ("1 ВВЕДЕНИЕ") is still
# recognisable as a structural element -- but the number itself is a
# violation (structural headings are not numbered), handled separately.
NUMBERED_STRUCTURAL_RE = re.compile(r"^(?:\d+(?:\.\d+)*[.)]?\s+)(?P<title>.+)$")

# Any numbered heading, any depth: "1 ...", "1.2 ...", "1.2.3 ..."
SECTION_HEADING_RE = re.compile(r"^(\d+(\.\d+)*)\s+(?![-–—])\S")
# A top-level "раздел" only (no dot in the number) -- per 3.4, only these
# must start on a new page; подразделы/пункты may continue on the same page.
TOP_LEVEL_SECTION_RE = re.compile(r"^(\d+)\s+(?![-–—])\S")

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
LIST_NAME_PERIOD_RE = re.compile(
    r"^([A-Za-z][A-Za-z0-9 .+_-]{0,40})\.\s+(?=[А-ЯЁA-Z])"
)


def _without_list_name_period(text):
    """Drop the period after a Latin product name in "draw.io. Описание…"."""
    match = LIST_NAME_PERIOD_RE.match(text or "")
    if match and not re.search(r"[а-яё]", match.group(1)):
        return text[match.end():]
    return text


def _without_initials_and_parentheses(text):
    """Ignore abbreviations/initials and parenthetical text in sentence counts."""
    text = re.sub(r"\([^)]*\)", " ", text or "")
    text = re.sub(r"\b[А-ЯЁA-Z]\.(?=\s*[А-ЯЁA-Z])", "", text)
    text = re.sub(
        r"\b(?:т|д|др|пр|им|г|гг|рис|табл|с|стр|п|пп|см)\.",
        "",
        text,
        flags=re.IGNORECASE,
    )
    return text

# Figure caption (STO 6.1.5-6.1.10): "Рисунок 1", "Рисунок 1.12" (numbered
# within a section), "Рисунок А.3" (numbered within appendix A), optionally
# followed by a dash and a name: "Рисунок 1 – Название". The whole paragraph
# text must match (a caption is its own paragraph, not embedded in running
# text -- an in-text reference like "в соответствии с рисунком 1" uses a
# lower-case "рисунком" and doesn't match).
FIGURE_CAPTION_RE = re.compile(
    r"^Рисунок\s+(?P<num>[А-ЯЁ]\.\d+(?:\.\d+)?|\d+(?:\.\d+)?)"
    r"(?:\s*(?P<dash>[-–—])\s*(?P<title>\S.*))?$"
)
CORRECT_CAPTION_DASH = "–"  # "–" en dash, the STO's preferred look
# STO 3.2/the document allow both a hyphen and an en dash in captions; only
# an em dash "—" is wrong (it is also flagged by ai_dash_suspicion).
ALLOWED_CAPTION_DASHES = {"–", "-"}

# An en dash directly between two letters is a typographic error: a compound
# word uses a hyphen ("информационно-аналитический"), while "–" is for ranges
# and for the separator in captions/explanations. Digits are excluded so that
# numeric ranges like "10–15" are not flagged.
EN_DASH_IN_WORD_RE = re.compile(
    r"(?<=[A-Za-zА-Яа-яЁё])–(?=[A-Za-zА-Яа-яЁё])"
)
# "III–IV степени" is a correct numeric range written in Roman numerals.
ROMAN_RANGE_RE = re.compile(r"\b[IVXLCDM]+–[IVXLCDM]+\b")

# Table caption (STO 6.2.5): "Таблица 1 – Название", optionally numbered
# within a section ("Таблица 2.1") or an appendix ("Таблица А.1").
TABLE_CAPTION_RE = re.compile(
    r"^Таблица\s+(?:№\s*)?(?P<num>[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*)"
    r"(?:\s*(?P<dash>[–—-])\s*(?P<title>\S.*))?$"
)
# "Продолжение таблицы 2" -- the repeated header of a split table.
TABLE_CONTINUATION_RE = re.compile(
    r"^Продолжение\s+таблицы\s+(?P<num>[А-ЯЁA-Z]\.\d+|\d+(?:\.\d+)*)(?P<dot>\.)?\s*$",
    re.IGNORECASE,
)
TABLE_CONTINUATION_LOOSE_RE = re.compile(r"^Продолжение\s+таблицы\b", re.IGNORECASE)

# Formula number at the end of a formula line: "(1)", "(2.1)", "(А.1)".
FORMULA_NUMBER_RE = re.compile(r"\((?P<num>\d+(?:\.\d+)?|[А-ЯЁA-Z]\.\d+)\)\s*$")
# A reference to a formula in the text: "по формуле (1)", "формула 2.1".
FORMULA_REF_RE = re.compile(
    r"формул\w*\s*\(?\s*(?P<num>\d+(?:\.\d+)?|[А-ЯЁA-Z]\.\d+)\s*\)?",
    re.IGNORECASE,
)
# A paragraph that starts the symbol explanation: "где t — время...".
WHERE_RE = re.compile(r"^где\b", re.IGNORECASE)

# Referat (STO 5.3): the first line gives the volume, then keywords. The
# wording/order is not fixed by the template, so check the required facts
# (pages, figures, tables, sources) rather than one exact phrase.
REFERAT_VOLUME_PATTERNS = (
    r"\d+\s*(?:[сc]\.|[сc](?:[,;]|\s|$)|стр\.|страниц\w*)",
    r"\d+\s*(?:рисун\w*|рис\.)",
    r"\d+\s*(?:таблиц\w*|табл\.)",
    r"\d+\s*(?:источник\w*)",
)
KEYWORDS_RE = re.compile(r"^ключевые\s+слова\s*:?\s*", re.IGNORECASE)


def _looks_like_volume_line(text):
    lower = (text or "").lower()
    if not re.search(r"отч[её]т|объ[её]м|пояснительн", lower):
        return False
    return all(re.search(pattern, lower) for pattern in REFERAT_VOLUME_PATTERNS)


def _looks_like_keywords(text):
    """Template examples may omit the "Ключевые слова:" label entirely."""
    content = KEYWORDS_RE.sub("", text or "").strip()
    items = [item.strip() for item in re.split(r"[,;]", content) if item.strip()]
    if not (5 <= len(items) <= 15):
        return False
    letters = [ch for ch in content if ch.isalpha()]
    if len(letters) < 5:
        return False
    uppercase = sum(1 for ch in letters if ch.isupper())
    return uppercase / len(letters) >= 0.8

# Bibliography (STO 5.9, 6.4): numbered entries and [3] / [10, с. 96] refs.
SOURCE_ENTRY_RE = re.compile(r"^(?P<num>\d+)(?P<sep>[.)])?\s+(?P<text>\S.*)$")
SOURCE_REF_RE = re.compile(r"\[(?P<num>\d+)(?:\s*,\s*с\.\s*\d+)?\]")
SOURCE_YEAR_RE = re.compile(r"\b(?:19|20)\d{2}\b")


def _source_reference_numbers(text):
    """Extract source numbers from [3], [10, с. 96], [17–23], [20, 23, 30]."""
    for bracket in re.finditer(r"\[([^\]]+)\]", text or ""):
        body = bracket.group(1)
        if ";" in body:
            # Array/interval/list with semicolons, e.g. "[0; 5)" or "[−6; −4; 0]".
            continue
        if re.search(r"\d+[.,]\d+\s*[;–—-]\s*\d+", body):
            # Decimal interval, e.g. "[0,05; 0,11]" -- not a citation.
            continue
        for token in re.split(r",", body):
            token = token.strip()
            token = re.sub(r"^с\.\s*", "", token, flags=re.IGNORECASE).strip()
            if re.fullmatch(r"\d+", token):
                yield int(token)
                continue
            range_match = re.fullmatch(r"(\d+)\s*[-–—]\s*(\d+)", token)
            if range_match:
                first, last = int(range_match.group(1)), int(range_match.group(2))
                if first <= last and last - first <= 100:
                    yield from range(first, last + 1)

APPENDIX_HEADING_RE = re.compile(r"^ПРИЛОЖЕНИЕ\s+(?P<letter>[А-ЯЁA-Z])$")
APPENDIX_LETTERS = "АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ"
APPENDIX_FORBIDDEN = set("ЁЗЙОЧЪЫЬ")

# Definitions/abbreviations (STO 5.8): "БД - база данных", one per line.
DEFINITION_ENTRY_RE = re.compile(
    r"^(?P<term>[А-ЯЁA-Z][А-ЯЁA-Z0-9 .\-]{0,24}?)\s*[-–]\s*(?P<descr>\S.*)$"
)
DEFINITION_BAD_SEPARATOR_RE = re.compile(
    r"^(?P<term>[А-ЯЁA-Z][А-ЯЁA-Z0-9 ]{0,20})\s*[:=]\s*\S"
)
CYRILLIC_ORDER = "АБВГДЕЁЖЗИЙКЛМНОПРСТУФХЦЧШЩЪЫЬЭЮЯ"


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


def is_blocking_issue(issue):
    """Info and an oversized-but-accepted referat do not block acceptance."""
    severity = getattr(issue, "severity", "")
    message = getattr(issue, "message", "") or ""
    if severity == "info":
        return False
    if getattr(issue, "rule_code", "") == "referat_format" and "принимается с предупреждением" in message:
        return False
    return True


def _document_default_font_name(document):
    """Concrete font from docDefaults/rPrDefault/rFonts, if it has one."""
    try:
        defaults = document.styles.element.find(qn("w:docDefaults"))
        rpr = defaults.find(qn("w:rPrDefault")).find(qn("w:rPr"))
        fonts = rpr.find(qn("w:rFonts"))
        if fonts is not None:
            name = fonts.get(qn("w:ascii"))
            if name:
                return name
    except Exception:
        return None
    return None


def _document_default_font_size(document):
    """Font size from docDefaults/rPrDefault/rPr/sz, if it has one."""
    try:
        defaults = document.styles.element.find(qn("w:docDefaults"))
        rpr = defaults.find(qn("w:rPrDefault")).find(qn("w:rPr"))
        size = rpr.find(qn("w:sz"))
        if size is not None:
            return Pt(int(size.get(qn("w:val"))) / 2)
    except Exception:
        return None
    return None


def _is_times_new_roman(name):
    """Accept Times New Roman and its common Word aliases (…CYR, …PSMT)."""
    normalized = re.sub(r"[^a-zа-я]+", " ", (name or "").lower()).strip()
    return "times" in normalized and "roman" in normalized


def _resolve_run_font_name(run, paragraph, document):
    if run.font.name:
        return run.font.name
    try:
        style = run.style
        while style is not None:
            if style.font.name:
                return style.font.name
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    try:
        style = paragraph.style
        while style is not None:
            if style.font.name:
                return style.font.name
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    # Google Docs often leaves highlighted/comment fragments without an
    # explicit rFonts value. Resolve them from the paragraph's other runs
    # instead of falling back to the (often Calibri) document default.
    try:
        names = [r.font.name for r in paragraph.runs if r.text.strip() and r.font.name]
        if names:
            return max(set(names), key=names.count)
    except Exception:
        pass
    try:
        normal = document.styles["Normal"]
        if normal.font.name:
            return normal.font.name
    except Exception:
        pass
    return _document_default_font_name(document)


def _resolve_run_font_size(run, paragraph, document):
    if run.font.size:
        return run.font.size
    try:
        style = run.style
        while style is not None:
            if style.font.size:
                return style.font.size
            style = getattr(style, "base_style", None)
    except Exception:
        pass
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
    return _document_default_font_size(document)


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


def _safe_float_close(value, target, tolerance=0.02):
    try:
        return abs(float(value) - target) < tolerance
    except (TypeError, ValueError):
        return False


def _is_appendix_heading_text(text):
    """True for "ПРИЛОЖЕНИЕ А"/"Приложение А. Название", not "Приложение А содержит ..."."""
    value = (text or "").strip()
    m = re.match(r"^(?i:приложение)\s+[А-ЯЁA-Z](.*)$", value, re.DOTALL)
    if not m:
        return False
    rest = m.group(1).lstrip()
    return not (rest and rest[0].islower())


def _structural_key(stripped_upper):
    """
    Canonical key of a structural element title, or None. Handles a
    mistakenly numbered title ("1 ВВЕДЕНИЕ") by stripping the number before
    looking the title up, and maps every lettered appendix ("ПРИЛОЖЕНИЕ А")
    onto the single key "ПРИЛОЖЕНИЕ".
    """
    text = (stripped_upper or "").strip()
    m = NUMBERED_STRUCTURAL_RE.match(text)
    title = m.group("title").strip() if m else text
    if title in STRUCTURAL_TITLES:
        return title
    if APPENDIX_TITLE_RE.match(title) or re.match(r"^ПРИЛОЖЕНИЕ\s+[А-ЯЁA-Z](?=\s|$)", title):
        return "ПРИЛОЖЕНИЕ"
    return None


def _looks_like_structural_title(stripped_upper):
    return _structural_key(stripped_upper) is not None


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


def _parse_figure_caption(stripped):
    """
    If `stripped` is a figure-caption paragraph ("Рисунок 1", "Рисунок 1.12",
    "Рисунок А.3 – Название"), return a dict describing it, else None.
    - appendix_letter: the appendix letter ("А", "Б", ...) if this is an
      appendix figure (STO 6.1.10), else None.
    - parts: tuple of int number components, e.g. (1,), (1, 12).
    - dash / title: the raw text between the number and the caption name, and
      the name itself, or (None, None) if there's no name (STO 6.1.5: a
      document with a single, unnamed figure is just "Рисунок 1").
    """
    m = FIGURE_CAPTION_RE.match(stripped)
    if not m:
        return None
    num = m.group("num")
    appendix_letter = None
    number_part = num
    if len(num) >= 2 and num[1] == "." and num[0].isalpha():
        appendix_letter = num[0]
        number_part = num[2:]
    try:
        parts = tuple(int(p) for p in number_part.split("."))
    except ValueError:
        return None
    return {
        "raw_num": num,
        "appendix_letter": appendix_letter,
        "parts": parts,
        "dash": m.group("dash"),
        "title": m.group("title"),
    }


def _figure_label(cap):
    num_str = ".".join(str(x) for x in cap["parts"])
    if cap["appendix_letter"]:
        return f"{cap['appendix_letter']}.{num_str}"
    return num_str


SOFT_HYPHEN = "­"

# Average glyph width for Times New Roman prose, as a fraction of the font
# size -- a rough approximation (real width varies per character), used only
# to *estimate* whether a caption will wrap onto more than one rendered line
# (python-docx has no layout engine and can't know this for certain).
AVG_CHAR_WIDTH_EM = 0.52


def _usable_body_width_pt(document):
    try:
        section = document.sections[0]
        # Length - Length returns a plain int (no .pt), not another Length --
        # re-wrap before converting.
        width = Emu(int(section.page_width) - int(section.left_margin) - int(section.right_margin))
        return width.pt
    except Exception:
        return None


def _caption_has_manual_line_break(paragraph):
    """True if the paragraph contains an explicit line break (Shift+Enter,
    <w:br/> with no type or type="textWrapping") -- a certain sign the
    caption spans more than one line, as opposed to a page break."""
    for run in paragraph.runs:
        for br in run._r.findall(qn("w:br")):
            if br.get(qn("w:type")) in (None, "textWrapping"):
                return True
    return False


def _estimate_caption_is_multiline(paragraph, stripped, document):
    """
    Best-effort guess at whether a figure-caption paragraph actually wraps
    onto more than one rendered line -- STO 6.1.9's single-line-spacing rule
    only applies when it does. Returns True/False, or None if the estimate
    is too close to call (in which case the caller should skip the spacing
    check rather than risk a false positive/negative).
    """
    if _caption_has_manual_line_break(paragraph):
        return True
    usable_pt = _usable_body_width_pt(document)
    if usable_pt is None:
        return None
    font_size = None
    for run in paragraph.runs:
        if run.text.strip():
            font_size = _resolve_run_font_size(run, paragraph, document)
            break
    if font_size is None:
        return None
    avg_char_width_pt = font_size.pt * AVG_CHAR_WIDTH_EM
    if avg_char_width_pt <= 0:
        return None
    max_chars = usable_pt / avg_char_width_pt
    char_count = len(stripped)
    if char_count <= max_chars * 0.85:
        return False
    if char_count >= max_chars * 1.15:
        return True
    return None


def _find_preceding_image_entry(parsed, paragraphs, caption_index):
    """
    Walk backwards from the paragraph just before a figure caption, through
    any blank spacer paragraphs, looking for the illustration it's captioning
    (an inline/floating image, per STO 6.1.8 the caption sits directly under
    it). Stops and returns None as soon as it hits real (non-blank) text
    that isn't an image, since that means there's no image directly above
    this caption to compare pages against.
    """
    j = caption_index - 1
    while j >= 0:
        prev_paragraph = paragraphs[parsed[j]["index"]]
        if _paragraph_has_visual_content(prev_paragraph):
            return parsed[j]
        if prev_paragraph.text.strip():
            return None
        j -= 1
    return None


def _image_has_following_caption(parsed, paragraphs, image_index):
    """
    The reverse of _find_preceding_image_entry: from an image-bearing
    paragraph, look at it (in case the image and its caption text share one
    paragraph) and then forward through blank spacers for a "Рисунок N ..."
    caption -- STO 6.1.8 requires every illustration to have one. Stops and
    returns False as soon as it hits other real text or another image first,
    since that means there's no caption directly under this one.
    """
    n = len(parsed)
    j = image_index
    first = True
    while j < n:
        para = paragraphs[parsed[j]["index"]]
        stripped = parsed[j]["text"].strip()
        if _parse_figure_caption(stripped) is not None:
            return True
        if re.match(r"(?i)^рисунок\s+\d+(?:\.\d+)*\s+\S", stripped):
            return True
        if not first:
            if stripped:
                return False
            if _paragraph_has_visual_content(para):
                return False
        first = False
        j += 1
    return False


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
    if _parse_figure_caption(stripped) is not None:
        return True
    if re.match(r"(?i)^при\s+ограничениях\b", stripped):
        return True
    if _parse_table_caption(stripped) is not None:
        return True
    if TABLE_CONTINUATION_LOOSE_RE.match(stripped):
        return True
    if WHERE_RE.match(stripped):
        return True
    # A short list item ("- да;") is still body text and must keep the
    # paragraph indent; don't skip it as a short caption-like line.
    if NUMBERED_ITEM_RE.match(stripped) or UNNUMBERED_ITEM_RE.match(stripped):
        return False
    # All-caps lines are labels/keywords rather than running prose; the
    # "justify the body text" rule does not apply to them.
    if not any(ch.islower() for ch in stripped):
        return True
    if _is_short_caption_like(stripped):
        return True
    return False


def _starts_new_page(parsed, i):
    entry = parsed[i]
    if i == 0:
        return True
    if entry.get("starts_new_page"):
        return True
    # A structural heading immediately after the contents starts a new page,
    # even when the TOC field swallowed the explicit page-break marker.
    previous_key = _structural_key(parsed[i - 1].get("text", "").strip().upper())
    if previous_key in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ"):
        return True
    return parsed[i - 1]["page_number"] != entry["page_number"]


def _is_toc_paragraph(entry):
    style = (entry.get("style_name") or "").strip().lower()
    text = (entry.get("text") or "").strip()
    if re.search(r"(?:\t|[.…]{2,})\s*\d+\s*$", text):
        return True
    return (
        style.startswith("toc")
        or style.startswith("оглавление")
        or style in ("toc", "оглавление")
    )


def _build_skip_indices(parsed):
    """
    Paragraph indices that must not be treated as body text or as section
    headings: the title page / assignment (everything before the first
    structural element), the table of contents, and the bibliography.

    Without this, the title page produces dozens of "not justified / no
    indent" findings, and TOC entries ("1 Анализ ... 19") and bibliography
    entries ("1 Иванов, И.И. ...") are mistaken for numbered section titles.
    """
    skip = {e["index"] for e in parsed if _is_toc_paragraph(e)}

    structural = [
        i for i, e in enumerate(parsed)
        if _looks_like_structural_title((e.get("text") or "").strip().upper())
    ]
    referat = next(
        (
            i for i, e in enumerate(parsed)
            if _structural_key((e.get("text") or "").strip().upper()) == "РЕФЕРАТ"
        ),
        None,
    )
    if referat is not None:
        # The title page and the assignment are not checked; the report starts
        # with the referat.
        skip.update(range(referat))
    elif structural:
        skip.update(range(structural[0]))

    for heading in (
        "СОДЕРЖАНИЕ",
        "ОГЛАВЛЕНИЕ",
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
        "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    ):
        for i, e in enumerate(parsed):
            if (e.get("text") or "").strip().upper() != heading:
                continue
            j = i + 1
            while j < len(parsed):
                if _looks_like_structural_title((parsed[j].get("text") or "").strip().upper()):
                    break
                skip.add(parsed[j]["index"])
                j += 1

    # Appendices commonly contain source code/listing. Their contents are not
    # checked for formatting (font, indent, lists, formulas, tables, ...);
    # only the appendix heading itself remains visible to the heading rules.
    appendix_starts = [
        i for i, e in enumerate(parsed)
        if _is_appendix_heading_text((e.get("text") or "").strip())
        and not _is_toc_paragraph(e)
    ]
    for pos, start in enumerate(appendix_starts):
        end = appendix_starts[pos + 1] if pos + 1 < len(appendix_starts) else len(parsed)
        skip.update(parsed[j]["index"] for j in range(start + 1, end))
    return skip


def _body_paragraphs(parsed, paragraphs, skip):
    """Yield only the paragraphs that are real document body text."""
    for entry in parsed:
        if entry["index"] in skip:
            continue
        yield entry, paragraphs[entry["index"]]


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
    # Text may live inside a content control (Google Docs wraps body
    # paragraphs in w:sdt, which python-docx's Paragraph.text does not see).
    text = "".join(node.text or "" for node in paragraph._p.iter(qn("w:t")))
    return not text.strip() and not _paragraph_has_visual_content(paragraph)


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


def _numbering_level_text(paragraph, document):
    """Return the lvlText of the paragraph's numbering level, if any."""
    num_pr = _get_numpr(paragraph)
    if num_pr is None:
        return None
    num_id, ilvl = num_pr
    num_id = str(num_id)
    ilvl = str(ilvl)
    try:
        numbering = document.part.numbering_part.element
    except Exception:
        return None
    for num in numbering.findall(qn("w:num")):
        if num.get(qn("w:numId")) != num_id:
            continue
        abstract_id = num.find(qn("w:abstractNumId")).get(qn("w:val"))
        for abstract in numbering.findall(qn("w:abstractNum")):
            if abstract.get(qn("w:abstractNumId")) != abstract_id:
                continue
            for level in abstract.findall(qn("w:lvl")):
                if level.get(qn("w:ilvl")) != ilvl:
                    continue
                lvl_text = level.find(qn("w:lvlText"))
                return lvl_text.get(qn("w:val")) if lvl_text is not None else None
    return None


def _is_multilevel_heading_numbering(paragraph, document):
    """A heading numbered "1.1" is not a list item for the list rule."""
    pPr = paragraph._p.pPr
    if pPr is not None and pPr.find(qn("w:outlineLvl")) is not None:
        return True
    lvl_text = _numbering_level_text(paragraph, document)
    return bool(lvl_text and lvl_text.count("%") >= 2)


def _get_numpr(paragraph):
    """(numId, ilvl) if this paragraph is part of a Word auto-numbered /
    bulleted list, else None."""
    pPr = paragraph._p.pPr
    if pPr is None:
        return None
    numPr = pPr.numPr
    if numPr is not None and numPr.numId is not None:
        ilvl = numPr.ilvl.val if numPr.ilvl is not None else 0
        return (numPr.numId.val, ilvl)
    # Numbering may live on the paragraph style rather than directly on the
    # paragraph (common for the "Список использованных источников" style).
    try:
        style = paragraph.style
        while style is not None:
            style_pPr = style.element.pPr
            style_numPr = style_pPr.numPr if style_pPr is not None else None
            if style_numPr is not None and style_numPr.numId is not None:
                ilvl = style_numPr.ilvl.val if style_numPr.ilvl is not None else 0
                return (style_numPr.numId.val, ilvl)
            style = getattr(style, "base_style", None)
    except Exception:
        pass
    return None


def _is_heading_paragraph(entry, paragraph):
    """True for structural/section headings (used by the bold check)."""
    text = (paragraph.text or "").strip()
    if not text:
        return False
    upper = text.upper()
    if entry.get("is_heading"):
        return True
    if _looks_like_structural_title(upper):
        return True
    if SECTION_HEADING_RE.match(text):
        return True
    if APPENDIX_HEADING_RE.match(upper):
        return True
    numpr = _get_numpr(paragraph)
    if numpr is not None:
        first_alpha = next((ch for ch in text if ch.isalpha()), None)
        if (
            numpr[1] > 0
            and len(text) < 160
            and text[-1] not in ".;:"
            and first_alpha is not None
            and first_alpha.isupper()
        ):
            return True
    return False


def _looks_like_proper_name_start(text):
    """A list item may legitimately start with a product/class/command name."""
    text = (text or "").lstrip()
    if not text:
        return False
    if text[0] in "«\"'":
        return True
    first = text.split()[0]
    if first and first[0].isascii() and first[0].isupper():
        return True  # Draw.io, EPE, Python, ...
    if len(first) >= 2 and first.isupper():
        return True  # API, SQL, ...
    if any(ch.isupper() for ch in first[1:]):
        return True  # CamelCase class names, УзелЭлектросети
    if re.match(r"^[a-z][a-z0-9.+_-]*\s*[–-]\s", text):
        return True  # k6 — ..., iOS — ...
    # "Электросеть – корневой класс..." is a defined term.
    if re.match(r"^[А-ЯЁ][^.!?]{0,80}\s[–-]\s", text):
        return True
    return False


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
                # Word bullet libraries use "-", "–", "‒", the Unicode minus
                # "−" and private-use dash glyphs; all are visually a dash and
                # are accepted. A real bullet "•" is still reported.
                marker = "-" if lvl_text.strip() in {
                    "-", "–", "—", "‒", "−", "﹣", "－", "\uf02d", "\uf0b7", "\u00ad",
                } else "•"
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


def _footer_object_has_page_field(footer):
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


def _footer_has_page_field(section):
    return _footer_object_has_page_field(section.footer)


def _footer_has_center_paragraph(section):
    footer = section.footer
    try:
        paragraphs = footer.paragraphs
    except Exception:
        return False
    for p in paragraphs:
        has_field = p._p.find(qn("w:fldSimple")) is not None
        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and (p.text.strip() or has_field):
            return True
        # Even if text is empty, tab-stop centered page-number fields are
        # common; still check alignment on any paragraph that has runs.
        if p.alignment == WD_ALIGN_PARAGRAPH.CENTER and len(p.runs) > 0:
            return True
    return False


def _parse_table_caption(stripped):
    """Parse "Таблица 1 – Название", "Таблица 2.1", "Таблица А.1"."""
    m = TABLE_CAPTION_RE.match(stripped)
    if not m:
        return None
    num = m.group("num")
    appendix_letter = None
    number_part = num
    if len(num) >= 2 and num[1] == "." and num[0].isalpha():
        appendix_letter = num[0]
        number_part = num[2:]
    try:
        parts = tuple(int(p) for p in number_part.split("."))
    except ValueError:
        return None
    return {
        "raw_num": num,
        "appendix_letter": appendix_letter,
        "parts": parts,
        "dash": m.group("dash"),
        "title": m.group("title"),
    }


def _is_table_caption_text(text):
    """True for a table caption/continuation, which has its own formatting rules."""
    stripped = (text or "").strip()
    return (
        _parse_table_caption(stripped) is not None
        or TABLE_CONTINUATION_LOOSE_RE.match(stripped) is not None
        or re.match(
            r"(?i)^таблица\s+(?:№\s*)?(?:\d+(?:\.\d+)*|[А-ЯЁA-Z]\.\d+)\s+\S",
            stripped,
        ) is not None
    )


def _iter_body_blocks(document):
    """Yield body-level blocks in document order: ("p", Paragraph) / ("tbl", Table)."""
    for child in document.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield "p", Paragraph(child, document)
        elif child.tag == qn("w:tbl"):
            yield "tbl", Table(child, document)


def _unique_table_cells(table):
    """Yield (row, column, cell) once per real cell (merged cells repeat)."""
    seen = []
    for row_idx, row in enumerate(table.rows):
        for col_idx, cell in enumerate(row.cells):
            tc = cell._tc
            if any(tc is previous for previous in seen):
                continue
            seen.append(tc)
            yield row_idx, col_idx, cell


def _cell_is_empty(cell):
    """A cell with a picture but no text is not empty."""
    cell_text = "".join(node.text or "" for node in cell._tc.iter(qn("w:t")))
    if cell_text.strip():
        return False
    for paragraph in cell.paragraphs:
        if _paragraph_has_visual_content(paragraph):
            return False
        if paragraph._p.find(".//" + qn("m:oMath")) is not None:
            return False
    return True


def _is_layout_table(table):
    """A 1-row table with one non-empty cell is a formula/object container."""
    unique_cells = list(_unique_table_cells(table))
    nonempty = [cell for _, _, cell in unique_cells if not _cell_is_empty(cell)]
    return len(table.rows) <= 1 and len(nonempty) <= 1


def _previous_block_is_formula_table(document, paragraph_index):
    paragraphs = document.paragraphs
    paragraph_paths = _paragraph_path_map(paragraphs)
    blocks = list(_iter_body_blocks(document))
    target = None
    for i, (kind, obj) in enumerate(blocks):
        if kind == "p" and _paragraph_index(paragraph_paths, obj) == paragraph_index:
            target = i
            break
    if target is None:
        return False
    for j in range(target - 1, -1, -1):
        kind, obj = blocks[j]
        if kind == "p":
            if not obj.text.strip():
                continue
            return False
        if kind == "tbl":
            return _is_layout_table(obj)
    return False


def _row_texts(table, row_index=0):
    """Texts of a table row, one per real (non-merged) cell."""
    if not table.rows or row_index >= len(table.rows):
        return []
    texts = []
    seen = []
    for cell in table.rows[row_index].cells:
        tc = cell._tc
        if any(tc is previous for previous in seen):
            continue
        seen.append(tc)
        texts.append(cell.text.strip())
    return texts


def _row_is_numeric(texts):
    return bool(texts) and all(not text or text.isdigit() for text in texts)


def _has_repeat_header(table):
    """True if Word is told to repeat the first row as a header."""
    if not table.rows:
        return False
    tr_pr = table.rows[0]._tr.find(qn("w:trPr"))
    return tr_pr is not None and tr_pr.find(qn("w:tblHeader")) is not None


def _next_table_block(blocks, start):
    """Index of the table that follows `start`, skipping blank paragraphs."""
    j = start + 1
    while j < len(blocks):
        kind, obj = blocks[j]
        if kind == "tbl":
            return j
        if obj.text.strip():
            return None
        j += 1
    return None


def _paragraph_path_map(paragraphs):
    """Map an XML path to the body paragraph index (stable across proxies)."""
    return {
        p._p.getroottree().getpath(p._p): i
        for i, p in enumerate(paragraphs)
    }


def _paragraph_index(paragraph_paths, paragraph):
    return paragraph_paths.get(paragraph._p.getroottree().getpath(paragraph._p))


def _table_cell_paragraphs(document, parsed, paragraphs, skip):
    """Yield (page_number, paragraph) for paragraphs inside body tables."""
    blocks = list(_iter_body_blocks(document))
    paragraph_paths = _paragraph_path_map(paragraphs)
    last_para_idx = None
    for kind, obj in blocks:
        if kind == "p":
            idx = _paragraph_index(paragraph_paths, obj)
            if idx is not None:
                last_para_idx = idx
            continue
        # A table is skipped when the paragraph right before it belongs to
        # the title page / assignment / TOC / bibliography.
        if last_para_idx is not None and last_para_idx in skip:
            continue
        page_number = parsed[last_para_idx]["page_number"] if last_para_idx is not None else None
        for _, _, cell in _unique_table_cells(obj):
            for paragraph in cell.paragraphs:
                yield page_number, paragraph


def _is_near_black(hex_value):
    """#222222 and similar dark greys read as black and are not a colour defect."""
    if not hex_value or len(hex_value) != 6:
        return False
    try:
        channels = [int(hex_value[i:i + 2], 16) for i in (0, 2, 4)]
    except ValueError:
        return False
    return max(channels) <= 0x40


def _paragraph_has_math(paragraph):
    """True if the paragraph contains a Word equation (OMML) object."""
    return paragraph._p.find(".//" + qn("m:oMath")) is not None


MONOSPACE_FONTS = {
    "courier new", "courier", "consolas", "lucida console", "lucida sans typewriter",
    "menlo", "monaco", "source code pro", "fira code", "jetbrains mono",
}
CODE_STYLE_MARKERS = ("код", "code", "листинг", "listing", "программа")


def _paragraph_is_code(paragraph, document):
    """
    Code/listing paragraphs are conventionally set in a monospaced font and a
    smaller size; they are not body prose and must not be judged by the
    14 pt / Times New Roman / indent rules.
    """
    style_name = (paragraph.style.name if paragraph.style is not None else "").lower()
    if any(marker in style_name for marker in CODE_STYLE_MARKERS):
        return True
    text = paragraph.text.strip()
    if re.search(
        r"\b(SELECT|FROM|WHERE|JOIN|ORDINALITY|FILTER|GROUP\s+BY|ORDER\s+BY)\b",
        text,
        re.IGNORECASE,
    ) and not text.endswith((".", "!", "?")):
        return True
    runs = [run for run in paragraph.runs if run.text and run.text.strip()]
    if not runs:
        return False
    monospaced = 0
    for run in runs:
        name = (_resolve_run_font_name(run, paragraph, document) or "").strip().lower()
        if name in MONOSPACE_FONTS:
            monospaced += 1
    return monospaced * 2 >= len(runs)


def _is_formula_paragraph(paragraph):
    """
    Best-effort detection of a *formula line* (not a body paragraph that
    merely contains inline math):
      * a numbered line ending with "(N)";
      * a short line containing "=" that does not read as a sentence;
      * a short centred/right-aligned line with an equation object.
    """
    text = paragraph.text.strip()
    if not text:
        return _paragraph_has_math(paragraph)
    if FORMULA_NUMBER_RE.search(text):
        return True
    if "=" in text and len(text) <= 80 and not text.endswith((".", ";", ":")):
        return True
    if _paragraph_has_math(paragraph):
        alignment = effective_alignment(paragraph)
        if alignment in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT) and len(text) <= 40:
            return True
    return False


def _formula_number(text):
    m = FORMULA_NUMBER_RE.search(text)
    return m.group("num") if m else None


def _structural_zone(parsed, key):
    """
    (start, end) paragraph indices of a structural element's body: from the
    heading itself (start) up to the next structural heading (end, exclusive).
    Returns None if the element is absent.
    """
    start = None
    for i, entry in enumerate(parsed):
        if _structural_key((entry.get("text") or "").strip().upper()) == key:
            start = i
            break
    if start is None:
        return None
    end = len(parsed)
    for j in range(start + 1, len(parsed)):
        if (
            _structural_key((parsed[j].get("text") or "").strip().upper()) is not None
            or _is_appendix_heading_text((parsed[j].get("text") or "").strip())
        ):
            end = j
            break
    return start, end


def _formula_explanation_indices(parsed, paragraphs):
    """
    Indices of a formula's "где ..." explanation and the symbol lines that
    follow it. Those lines often start with a dash and contain inline math,
    but they are not list items or formula lines.
    """
    result = set()
    in_explanation = False
    for i, entry in enumerate(parsed):
        paragraph = paragraphs[entry["index"]]
        text = paragraph.text.strip()
        if WHERE_RE.match(text):
            in_explanation = True
            result.add(i)
            continue
        if in_explanation:
            if not text:
                result.add(i)
                continue
            if _paragraph_has_math(paragraph) or text.startswith((",", "-", "–", "—")):
                result.add(i)
                continue
            # Symbol lines often start with a letter ("Q, K, V – матрицы...")
            # rather than a dash; they still belong to the explanation block.
            if (
                len(text) <= 160
                and re.search(r"\s[-–—]\s", text)
                and text.rstrip().endswith((";", ",", "."))
            ):
                result.add(i)
                continue
            in_explanation = False
    return result


def _metadata_page_count(document):
    """Read <Pages> from docProps/app.xml, if the document has it."""
    try:
        for part in document.part.package.iter_parts():
            if str(part.partname) == "/docProps/app.xml":
                xml = part.blob.decode("utf-8", "ignore")
                match = re.search(r"<Pages>(\d+)</Pages>", xml)
                if match:
                    return int(match.group(1))
    except Exception:
        return None
    return None


def _has_toc_field(document):
    """True if the document contains a real Word TOC field (auto-updated)."""
    for instr in document.element.body.iter(qn("w:instrText")):
        if "TOC" in (instr.text or "").upper():
            return True
    for fld in document.element.body.iter(qn("w:fldSimple")):
        if "TOC" in (fld.get(qn("w:instr")) or "").upper():
            return True
    return False


def run_checks(document, enabled_rule_codes, excluded_pages, precomputed_paragraphs=None,
               source_path=None, pdf_path=None):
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
    skip = _build_skip_indices(parsed)
    code_indices = {
        entry["index"]
        for entry in parsed
        if entry["index"] not in skip
        and _paragraph_is_code(paragraphs[entry["index"]], document)
    }
    formula_indices = {
        entry["index"]
        for entry in parsed
        if entry["index"] not in skip
        and entry["index"] not in code_indices
        and _is_formula_paragraph(paragraphs[entry["index"]])
    }
    body_skip = (
        skip
        | _formula_explanation_indices(parsed, paragraphs)
        | formula_indices
        | code_indices
    )

    # 1. margins (document-level) -- STO 3.2: слева 30 мм, справа 15 мм,
    # сверху и снизу 20 мм. Checked for every section: a landscape section
    # for a wide table often has different margins of its own.
    if enabled("margins"):
        checks = [
            ("left_margin", Cm(3), "Левое"),
            ("right_margin", Cm(1.5), "Правое"),
            ("top_margin", Cm(2), "Верхнее"),
            ("bottom_margin", Cm(2), "Нижнее"),
        ]
        for section_idx, section in enumerate(document.sections):
            # Landscape sections are used for wide tables/figures; their
            # margins follow the template and are not the portrait page layout.
            if section.orientation == WD_ORIENT.LANDSCAPE:
                continue
            for attr, expected, label in checks:
                try:
                    actual = getattr(section, attr, None)
                except (ValueError, TypeError):
                    # Google Docs export sometimes writes fractional twips.
                    continue
                if actual is None:
                    continue
                if abs(actual - expected) > CM_TOLERANCE:
                    actual_cm = round(actual / Cm(1), 2)
                    expected_cm = round(expected / Cm(1), 2)
                    where = (
                        f" (секция {section_idx + 1})"
                        if len(document.sections) > 1 else ""
                    )
                    issues.append(Issue(
                        "margins", "error",
                        f"{label} поле должно быть {expected_cm} см, обнаружено {actual_cm} см{where}.",
                        paragraph_index=-1, page_number=None, excerpt="",
                    ))

    # 2 & 3: font_name / font_size (per paragraph, dedup). STO 3.2: Times New
    # Roman, кегль 12-14 пт (высота знаков не менее 1.8 мм).
    font_name_enabled = enabled("font_name")
    font_size_enabled = enabled("font_size")
    if font_name_enabled or font_size_enabled:
        for entry in parsed:
            idx = entry["index"]
            if idx in body_skip:
                continue
            paragraph = paragraphs[idx]
            if not paragraph.text.strip():
                continue
            if _paragraph_has_math(paragraph):
                # Equation runs use the math font (KaTeX_Main/Cambria Math);
                # that is not a body-text font violation.
                continue
            text_runs = [run for run in paragraph.runs if run.text.strip()]
            total_chars = sum(len(run.text.strip()) for run in text_runs)
            min_wrong_chars = max(5, int(total_chars * 0.1))

            wrong_names = {}
            first_name_run = {}
            wrong_sizes = {}
            first_size_run = {}
            for run in text_runs:
                if font_name_enabled:
                    name = _resolve_run_font_name(run, paragraph, document)
                    if name and name.strip().lower().startswith(("katex", "cambria math")):
                        continue
                    if name and not _is_times_new_roman(name):
                        key = name.strip()
                        wrong_names[key] = wrong_names.get(key, 0) + len(run.text.strip())
                        first_name_run.setdefault(key, run)
                if font_size_enabled and not (run.font.superscript or run.font.subscript):
                    size = _resolve_run_font_size(run, paragraph, document)
                    if size is not None and abs(size.pt - 14) > 0.1:
                        pt = round(size.pt, 1)
                        wrong_sizes[pt] = wrong_sizes.get(pt, 0) + len(run.text.strip())
                        first_size_run.setdefault(pt, run)

            if wrong_names and sum(wrong_names.values()) >= min_wrong_chars:
                name = max(wrong_names, key=wrong_names.get)
                run = first_name_run[name]
                issues.append(Issue(
                    "font_name", "error",
                    f"Шрифт должен быть Times New Roman, обнаружено «{name}» "
                    f"(фрагмент «{_excerpt(run.text, 40)}»).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

            if wrong_sizes and sum(wrong_sizes.values()) >= min_wrong_chars:
                pt = max(wrong_sizes, key=wrong_sizes.get)
                run = first_size_run[pt]
                if pt < 12:
                    severity = "error"
                    message = f"Кегль шрифта должен быть 14 пт, обнаружено {pt:g} пт"
                elif pt < 14:
                    severity = "warning"
                    message = f"Кегль шрифта должен быть 14 пт, обнаружено {pt:g} пт"
                else:
                    severity = "warning"
                    message = f"Кегль шрифта рекомендуется 14 пт, обнаружено {pt:g} пт"
                issues.append(Issue(
                    "font_size", severity,
                    message + f" (фрагмент «{_excerpt(run.text, 40)}»).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

    # 4. no_bold -- STO 3.2: "полужирный шрифт не применяется".
    if enabled("no_bold"):
        for entry in parsed:
            idx = entry["index"]
            if idx in body_skip:
                continue
            paragraph = paragraphs[idx]
            if _is_heading_paragraph(entry, paragraph):
                continue
            text = paragraph.text
            if not text.strip():
                continue
            if any(
                effective_bold(run, paragraph)
                and re.search(r"[0-9A-Za-zА-Яа-яЁё]", run.text)
                for run in paragraph.runs
                if run.text.strip()
            ):
                issues.append(Issue(
                    "no_bold", "warning",
                    "Полужирное начертание не применяется в тексте учебного документа.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 4b. heading_bold -- headings must not be semi-bold/bold.
    if enabled("heading_bold"):
        for entry in parsed:
            idx = entry["index"]
            if idx in body_skip:
                continue
            paragraph = paragraphs[idx]
            if not _is_heading_paragraph(entry, paragraph):
                continue
            text = paragraph.text
            if any(
                effective_bold(run, paragraph)
                and re.search(r"[0-9A-Za-zА-Яа-яЁё]", run.text)
                for run in paragraph.runs
                if run.text.strip()
            ):
                issues.append(Issue(
                    "heading_bold", "warning",
                    "Заголовок не должен быть полужирным.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 5. alignment_justify
    if enabled("alignment_justify"):
        for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip):
            idx = entry["index"]
            text = entry["text"]
            if effective_alignment(paragraph) == WD_ALIGN_PARAGRAPH.CENTER:
                continue
            if _is_table_caption_text(text):
                continue
            if _get_numpr(paragraph) is not None:
                continue
            if _is_skippable_for_body_rules(entry, text):
                continue
            if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.JUSTIFY:
                issues.append(Issue(
                    "alignment_justify", "warning",
                    "Основной текст должен быть выровнен по ширине страницы.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 6. line_spacing
    if enabled("line_spacing"):
        for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip):
            idx = entry["index"]
            text = entry["text"]
            if effective_alignment(paragraph) == WD_ALIGN_PARAGRAPH.CENTER:
                continue
            if _is_table_caption_text(text):
                continue
            if _get_numpr(paragraph) is not None:
                continue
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
        for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip):
            idx = entry["index"]
            text = entry["text"]
            stripped = text.strip()
            if effective_alignment(paragraph) == WD_ALIGN_PARAGRAPH.CENTER:
                continue
            if _is_table_caption_text(stripped):
                continue
            if TABLE_CONTINUATION_LOOSE_RE.match(stripped):
                continue
            if (
                _get_numpr(paragraph) is not None
                or NUMBERED_ITEM_RE.match(stripped)
                or UNNUMBERED_ITEM_RE.match(stripped)
            ):
                # List items are indented by the numbering definition (or by
                # the list_item_format rule for typed markers).
                continue
            if _is_skippable_for_body_rules(entry, text):
                continue
            indent = effective_first_line_indent(paragraph)
            if indent is None:
                issues.append(Issue(
                    "paragraph_indent", "warning",
                    "Абзацный отступ должен быть 1.25 см (не задан).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))
                continue
            if abs(indent - EXPECTED_INDENT) > INDENT_TOLERANCE:
                actual_cm = round(indent / Cm(1), 2)
                issues.append(Issue(
                    "paragraph_indent", "warning",
                    f"Абзацный отступ должен быть 1.25 см, обнаружено {actual_cm} см.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 8. structural_heading_format -- STO 4.1.2: по центру, без точки в
    # конце, прописными буквами, не подчёркнут, не нумеруется; 3.4: с новой
    # страницы.
    if enabled("structural_heading_format"):
        for i, entry in enumerate(parsed):
            idx = entry["index"]
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            text = paragraph.text
            stripped = text.strip()
            if not stripped:
                continue
            upper = stripped.upper()
            if (
                re.match(r"^(?i:приложение)\s+[А-ЯЁA-Z]", stripped)
                and not _is_appendix_heading_text(stripped)
            ):
                continue
            if _structural_key(upper) is None:
                continue

            reasons = []
            if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                reasons.append("должен быть выровнен по центру")
            if stripped.endswith("."):
                reasons.append("не должен содержать точку в конце")
            has_underline = any(run.underline for run in paragraph.runs if run.text.strip())
            if has_underline:
                reasons.append("не должен быть подчёркнут")
            appendix_heading_line = bool(
                re.match(r"^ПРИЛОЖЕНИЕ\s+[А-ЯЁA-Z]", stripped)
                and stripped.splitlines()
                and stripped.splitlines()[0] == stripped.splitlines()[0].upper()
            )
            if stripped != upper and not effective_all_caps(paragraph) and not appendix_heading_line:
                reasons.append("должен быть напечатан прописными буквами")
            if NUMBERED_STRUCTURAL_RE.match(stripped):
                reasons.append("не должен быть пронумерован")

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
    # буквы, без точки после номера и в конце, не подчёркнут; 4.1.4/4.1.7:
    # разделы, подразделы, пункты и подпункты записываются с абзацного
    # отступа (красная строка), как обычный текст -- в отличие от заголовков
    # структурных элементов (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ и т.п.), которые по 4.1.2
    # центрируются и отступа не имеют; те не попадают в эту проверку, так
    # как не начинаются с номера и не матчатся SECTION_HEADING_RE.
    if enabled("section_heading_format"):
        for entry in parsed:
            idx = entry["index"]
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            text = paragraph.text
            stripped = text.strip()
            if re.match(r"^\d+\xa0", stripped):
                # "1<NBSP>..." is a manually numbered list item, not a section.
                continue
            if re.match(r"^\d+\s", stripped) and stripped.endswith("."):
                # "1 Производительность. ..." is a numbered requirement, not a heading.
                continue
            m = SECTION_HEADING_RE.match(stripped)
            if not m:
                continue
            # A numbered structural title ("1 ВВЕДЕНИЕ") is handled by
            # structural_heading_format; don't report it twice.
            if _structural_key(stripped.upper()) is not None:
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
            if SOFT_HYPHEN in stripped:
                reasons.append("не должен содержать переносов слов")
            rest = stripped[len(number):].lstrip(". \t")
            first_alpha = next((ch for ch in rest if ch.isalpha()), None)
            if first_alpha and first_alpha.islower():
                reasons.append("должен начинаться с прописной буквы")
            indent = effective_first_line_indent(paragraph)
            if indent is None:
                style_name = (paragraph.style.name or "").lower()
                if not style_name.startswith(("heading", "заголовок")):
                    reasons.append("должен иметь абзацный отступ (красную строку) 1.25 см")
            elif abs(indent - EXPECTED_INDENT) > INDENT_TOLERANCE:
                actual_cm = round(indent / Cm(1), 2)
                reasons.append(f"абзацный отступ (красная строка) должен быть 1.25 см, обнаружено {actual_cm} см")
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
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            stripped = paragraph.text.strip()
            if re.match(r"^\d+\xa0", stripped):
                continue
            if re.match(r"^\d+\s", stripped) and stripped.endswith("."):
                continue
            if not TOP_LEVEL_SECTION_RE.match(stripped):
                continue
            if _structural_key(stripped.upper()) is not None:
                continue
            if not _starts_new_page(parsed, i):
                issues.append(Issue(
                    "section_new_page", "warning",
                    f"Раздел «{_excerpt(stripped, 60)}» должен начинаться с новой страницы.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

    # 11. list_item_format -- STO 4.1.10. Two styles are allowed:
    #   * one-sentence items: lower-case first letter, ";" between items,
    #     "." after the last one;
    #   * multi-sentence items: every item starts with a capital letter and
    #     ends with ".", and all items in the list follow the same style.
    if enabled("list_item_format"):
        numbering_map = _build_numbering_map(document)
        i = 0
        n = len(parsed)
        while i < n:
            entry = parsed[i]
            if entry["index"] in body_skip:
                i += 1
                continue
            paragraph = paragraphs[entry["index"]]
            stripped = paragraph.text.strip()
            if re.match(r"^\d+(?:\.\d+)*\s+[А-ЯЁ]", stripped):
                # Numbered section heading even when it has no heading style.
                i += 1
                continue
            if stripped[:1] in ("-", "–", "—") and _paragraph_has_math(paragraph):
                # A formula-definition list item: the text starts with a
                # rendered symbol, so its visible body is not a text list.
                i += 1
                continue
            first_alpha = next((ch for ch in stripped if ch.isalpha()), None)
            if (
                _get_numpr(paragraph) is not None
                and stripped
                and stripped[-1] not in ".;:"
                and first_alpha is not None
                and first_alpha.isupper()
                and len(stripped) < 160
            ):
                # Auto-numbered section heading ("3 Анализ...", "3.1 Поиск...")
                # has no sentence-ending punctuation and is not a list item.
                i += 1
                continue
            if SECTION_HEADING_RE.match(stripped) or entry.get("is_heading"):
                # "3 Анализ..." and "3.1 Поиск..." are section headings with
                # Word auto-numbering, not numbered list items.
                i += 1
                continue
            if _is_multilevel_heading_numbering(paragraph, document):
                i += 1
                continue
            item = _classify_list_item(entry, paragraph, stripped, numbering_map)
            if item is None:
                i += 1
                continue

            run = []
            while i < n:
                e2 = parsed[i]
                if e2["index"] in body_skip:
                    break
                p2 = paragraphs[e2["index"]]
                s2 = p2.text.strip()
                first_alpha2 = next((ch for ch in s2 if ch.isalpha()), None)
                if (
                    e2.get("is_heading")
                    or SECTION_HEADING_RE.match(s2)
                    or (
                        _get_numpr(p2) is not None
                        and s2
                        and s2[-1] not in ".;:"
                        and first_alpha2 is not None
                        and first_alpha2.isupper()
                        and len(s2) < 160
                    )
                ):
                    break
                c2 = _classify_list_item(e2, p2, s2, numbering_map)
                if c2 is None:
                    break
                run.append((e2, s2, c2))
                i += 1

            bodies = [body.rstrip() for _, _, (_, _, body) in run]
            # A lone paragraph that looks like a list item is often a numbered
            # heading or a continuation that the classifier could not join to
            # its neighbours. Don't report the whole list as non-uniform in
            # that case.
            if len(run) == 1:
                continue
            single_ok = (
                all(b.endswith(";") for b in bodies[:-1])
                and bodies[-1].endswith(".")
            )
            multi_ok = all(b.endswith(".") for b in bodies)
            all_semicolon = all(b.endswith(";") for b in bodies)
            multi = multi_ok and not single_ok
            uniform = single_ok or multi_ok or all_semicolon

            for j, (e2, s2, (kind, marker, body)) in enumerate(run):
                is_last = j == len(run) - 1
                reasons = []

                if marker is not None:
                    if kind == "numbered":
                        if marker != ")":
                            reasons.append('нумерованный пункт списка должен иметь вид «N)», без точки')
                    elif marker not in ("-", "–"):
                        reasons.append(
                            'ненумерованный пункт списка должен начинаться с дефиса «-» '
                            'или короткого тире «–»'
                        )

                body_stripped = body.rstrip()
                first_alpha = next((ch for ch in body_stripped if ch.isalpha()), None)
                if (
                    not multi
                    and first_alpha
                    and first_alpha.isupper()
                    and not _looks_like_proper_name_start(body_stripped)
                ):
                    reasons.append(
                        "предложение в пункте списка должно начинаться с маленькой буквы, "
                        "если это не имя собственное"
                    )
                # Punctuation/uniformity/sentence-count checks are intentionally
                # not applied: nested and technical lists routinely mix ";"
                # and "." and cannot be classified reliably without layout.

                # A Word auto-list gets its visible indent from the numbering
                # definition (left/hanging indent), not from firstLine. Only
                # typed list items carry the red-line indent in the paragraph.
                if _get_numpr(paragraphs[e2["index"]]) is None and kind == "numbered":
                    indent = effective_first_line_indent(paragraphs[e2["index"]])
                    if indent is None:
                        reasons.append("пункт списка должен иметь абзацный отступ 1.25 см")
                    elif abs(indent - EXPECTED_INDENT) > INDENT_TOLERANCE:
                        reasons.append(
                            f"абзацный отступ пункта списка должен быть 1.25 см, "
                            f"обнаружено {round(indent / Cm(1), 2)} см"
                        )

                if reasons:
                    issues.append(Issue(
                        "list_item_format", "warning",
                        f"Пункт списка «{_excerpt(s2, 60)}»: " + "; ".join(reasons) + ".",
                        paragraph_index=e2["index"], page_number=e2["page_number"],
                        excerpt=_excerpt(s2),
                    ))

    # 12. figure_caption_format -- STO 6.1.3, 6.1.5-6.1.10: подрисуночная
    # подпись ("Рисунок N – Название") располагается по центру страницы,
    # наименование (при наличии) отделяется от номера тире «–» и начинается
    # с прописной буквы, без точки в конце и без переноса слов; если подпись
    # занимает несколько строк (оценивается приблизительно по ширине текста
    # и размеру шрифта, т.к. python-docx не делает вёрстку), они печатаются
    # через один (одинарный) междустрочный интервал, а не через полуторный,
    # как остальной текст. Рисунки нумеруются сквозной нумерацией по
    # document (или в пределах раздела: "1.12"), кроме рисунков в
    # приложениях, у которых отдельная нумерация в пределах каждого
    # приложения ("А.3", "Б.1", ...). На каждый рисунок должна быть ссылка в
    # тексте, и сам рисунок должен располагаться после неё, а не раньше.
    # Рисунок и его подпись обязаны быть на одной странице, и у каждой
    # иллюстрации должна быть подпись.
    if enabled("figure_caption_format"):
        captions = []
        for entry in parsed:
            idx = entry["index"]
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            stripped = entry["text"].strip()
            parsed_caption = _parse_figure_caption(stripped)
            if parsed_caption is None:
                continue
            captions.append((entry, paragraph, stripped, parsed_caption))

        for entry, paragraph, stripped, cap in captions:
            idx = entry["index"]
            reasons = []

            if effective_alignment(paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                reasons.append("подпись должна быть выровнена по центру страницы")

            title = cap["title"]
            dash = cap["dash"]
            if dash is not None:
                if dash not in ALLOWED_CAPTION_DASHES:
                    reasons.append(
                        f"номер и название должны разделяться тире «{CORRECT_CAPTION_DASH}» "
                        f"(обнаружено «{dash}»)"
                    )
                if title:
                    if title.endswith("."):
                        reasons.append("название рисунка не должно заканчиваться точкой")
                    first_alpha = next((ch for ch in title if ch.isalpha()), None)
                    if first_alpha and first_alpha.islower():
                        reasons.append("название рисунка должно начинаться с прописной буквы")

            if SOFT_HYPHEN in stripped:
                reasons.append("перенос слов в наименовании рисунка не допускается")

            # STO 6.1.8: the caption sits directly under its illustration --
            # they must render on the same page, not be split by a page break.
            if not _paragraph_has_visual_content(paragraph):
                image_entry = _find_preceding_image_entry(parsed, paragraphs, idx)
                if image_entry is not None:
                    if image_entry["page_number"] != entry["page_number"]:
                        reasons.append(
                            "рисунок и его подпись должны находиться на одной странице "
                            f"(изображение на странице {image_entry['page_number']}, "
                            f"подпись на странице {entry['page_number']})"
                        )
                    image_paragraph = paragraphs[image_entry["index"]]
                    image_widths = []
                    for extent in image_paragraph._p.findall(".//" + qn("wp:extent")):
                        try:
                            image_widths.append(int(extent.get("cx")) / 12700)
                        except (TypeError, ValueError):
                            pass
                    body_width = _usable_body_width_pt(document) or 0
                    full_width_image = bool(image_widths and body_width and max(image_widths) >= body_width * 0.85)
                    if not full_width_image and effective_alignment(image_paragraph) != WD_ALIGN_PARAGRAPH.CENTER:
                        reasons.append("рисунок должен быть выровнен по центру страницы")

            # STO 6.1.9's "single interval" rule for the caption only applies
            # when the caption actually spans more than one rendered line --
            # for a single-line caption, its line-spacing setting has no
            # visible effect either way, so don't flag it.
            # Line wrapping of a caption cannot be detected reliably without a
            # layout engine (python-docx has none). Do not flag spacing here;
            # the caption's actual line-spacing is checked by the general
            # paragraph line-spacing rule where it can be resolved.

            if reasons:
                issues.append(Issue(
                    "figure_caption_format", "warning",
                    f"Подпись «{_excerpt(stripped, 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(stripped),
                ))

        # Numbering: sequential within the document (or within each section,
        # for the "1.12" scheme), separately for each appendix letter.
        main_captions = [(e, p, s, c) for e, p, s, c in captions if c["appendix_letter"] is None]
        appendix_captions = [(e, p, s, c) for e, p, s, c in captions if c["appendix_letter"] is not None]

        def _check_sequence(group, label_fn):
            expected = 1
            seen = set()
            for e, p, s, c in group:
                seq = c["parts"][-1]
                if seq in seen:
                    issues.append(Issue(
                        "figure_caption_format", "warning",
                        f"Подпись «{_excerpt(s, 60)}»: повторяющийся номер рисунка {label_fn(c)}.",
                        paragraph_index=e["index"], page_number=e["page_number"],
                        excerpt=_excerpt(s),
                    ))
                elif seq != expected:
                    issues.append(Issue(
                        "figure_caption_format", "warning",
                        f"Подпись «{_excerpt(s, 60)}»: рисунки должны быть пронумерованы по порядку "
                        f"(ожидался номер {expected}, обнаружен {label_fn(c)}).",
                        paragraph_index=e["index"], page_number=e["page_number"],
                        excerpt=_excerpt(s),
                    ))
                seen.add(seq)
                expected = seq + 1

        # Main body: either a flat sequence ("Рисунок 1", "Рисунок 2", ...) or
        # numbered within each section ("Рисунок 1.12", "Рисунок 2.1", ...)
        # per STO 6.1.6 -- group accordingly.
        if any(len(c["parts"]) == 2 for _, _, _, c in main_captions):
            by_section = {}
            for e, p, s, c in main_captions:
                section = c["parts"][0] if len(c["parts"]) == 2 else None
                by_section.setdefault(section, []).append((e, p, s, c))
            for section, group in by_section.items():
                _check_sequence(group, lambda c: ".".join(str(x) for x in c["parts"]))
        else:
            _check_sequence(main_captions, lambda c: str(c["parts"][-1]))

        by_appendix = {}
        for e, p, s, c in appendix_captions:
            by_appendix.setdefault(c["appendix_letter"], []).append((e, p, s, c))
        for letter, group in by_appendix.items():
            _check_sequence(group, lambda c: f"{c['appendix_letter']}.{c['parts'][-1]}")

        # STO 6.1.3/6.1.7: every illustration must be referenced somewhere in
        # the running text ("в соответствии с рисунком 1...", "на рисунке
        # 1.12", "рисунок А.3 иллюстрирует..."), and must be placed
        # immediately after the text where it's first mentioned -- so that
        # first mention should come *before* the caption in document order,
        # not after.
        caption_paragraph_indices = {e["index"] for e, _, _, _ in captions}
        for entry, paragraph, stripped, cap in captions:
            idx = entry["index"]
            label = _figure_label(cap)
            ref_re = re.compile(r"\bрисун\w*\s+" + re.escape(label) + r"\b", re.IGNORECASE)
            list_ref_re = re.compile(r"\bрисун\w*\b", re.IGNORECASE)
            first_ref_idx = None
            for other_entry in parsed:
                other_idx = other_entry["index"]
                if other_idx in caption_paragraph_indices or other_idx in skip:
                    continue
                other_text = other_entry["text"]
                referenced = ref_re.search(other_text) is not None
                if not referenced:
                    for m in list_ref_re.finditer(other_text):
                        tail = other_text[m.end():m.end() + 100]
                        if re.search(r"(?<![\d.])" + re.escape(label) + r"(?!\d)", tail):
                            referenced = True
                            break
                if referenced:
                    first_ref_idx = other_idx
                    break
            if first_ref_idx is None:
                issues.append(Issue(
                    "figure_caption_format", "warning",
                    f"Рисунок {label}: в тексте документа нет ссылки на этот рисунок "
                    f"(например, «в соответствии с рисунком {label}»).",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(stripped),
                ))
            elif first_ref_idx > idx:
                issues.append(Issue(
                    "figure_caption_format", "warning",
                    f"Рисунок {label}: иллюстрация расположена раньше своего первого упоминания "
                    "в тексте -- она должна располагаться непосредственно после текста, в "
                    "котором упоминается впервые.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(stripped),
                ))

        # STO 6.1.8: every illustration must have a caption ("Рисунок N ...").
        # Walk every image-bearing paragraph and check it has one directly
        # under it (or shares its own paragraph with one).
        for entry in parsed:
            idx = entry["index"]
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            if not _paragraph_has_visual_content(paragraph):
                continue
            if not _image_has_following_caption(parsed, paragraphs, idx):
                issues.append(Issue(
                    "figure_caption_format", "warning",
                    "У иллюстрации отсутствует подпись «Рисунок N – Название» под ней.",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

    # 13. ai_dash_suspicion -- длинное тире «—» (em dash) редко встречается в
    # текстах, набранных вручную в Word (обычная раскладка не даёт его без
    # автозамены), но регулярно появляется в тексте, сгенерированном
    # нейросетями. Не входит в СТО, это отдельная эвристика.
    if enabled("ai_dash_suspicion"):
        for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip):
            idx = entry["index"]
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

    # 14a. dash_usage -- a short en dash "–" is allowed in ranges, captions
    # and list markers, but not inside a compound word, where a hyphen "-"
    # is required ("информационно-аналитический", not "информационно–аналитический").
    if enabled("dash_usage"):
        for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip):
            text = paragraph.text
            without_roman_ranges = ROMAN_RANGE_RE.sub(
                lambda match: " " * len(match.group()), text
            )
            match = EN_DASH_IN_WORD_RE.search(without_roman_ranges)
            if match:
                fragment = text[max(0, match.start() - 18):match.end() + 18]
                issues.append(Issue(
                    "dash_usage", "warning",
                    "Внутри слова используется короткое тире «–», а не дефис "
                    f"«-» (фрагмент «{_excerpt(fragment, 50)}»).",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 14. empty_space -- пустые абзацы и ручные разрывы страниц не должны
    # использоваться, кроме как непосредственно перед началом нового
    # раздела верхнего уровня (не подраздела) или структурного элемента
    # (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ, ПРИЛОЖЕНИЕ и
    # т.п.), которые по 3.4 обязаны начинаться с новой страницы.
    if enabled("empty_space"):
        n = len(parsed)

        def _next_nonblank_index(from_idx):
            j = from_idx
            while j < n and _is_blank_for_empty_space(paragraphs[parsed[j]["index"]]):
                j += 1
            return j if j < n else None

        # Everything before the very first qualifying heading is treated as
        # front matter (title page, "Задание" form, ...) -- STO 5.1
        # conventionally lays these out with blank paragraphs for vertical
        # positioning, so don't flag that.
        front_matter_end = next(
            (k for k, e in enumerate(parsed) if _is_new_page_worthy_heading(paragraphs[e["index"]].text.strip())),
            n,
        )

        i = 0
        while i < n:
            entry = parsed[i]
            paragraph = paragraphs[entry["index"]]

            if _is_blank_for_empty_space(paragraph):
                run_start = i
                while i < n and _is_blank_for_empty_space(paragraphs[parsed[i]["index"]]):
                    i += 1
                if run_start < front_matter_end or parsed[run_start]["index"] in skip:
                    continue

                first_paragraph = paragraphs[parsed[run_start]["index"]]
                if (
                    first_paragraph._p.find(".//" + qn("w:br")) is not None
                    or first_paragraph._p.find(".//" + qn("w:sectPr")) is not None
                    or effective_page_break_before(first_paragraph)
                ):
                    # An empty paragraph carrying a page/section break is a
                    # layout marker, not a stray blank line.
                    continue

                prev_pos = run_start - 1
                while prev_pos >= 0 and _is_blank_for_empty_space(paragraphs[parsed[prev_pos]["index"]]):
                    prev_pos -= 1
                next_pos = i
                while next_pos < n and _is_blank_for_empty_space(paragraphs[parsed[next_pos]["index"]]):
                    next_pos += 1
                prev_text = parsed[prev_pos]["text"].strip() if prev_pos >= 0 else ""
                next_text = parsed[next_pos]["text"].strip() if next_pos < n else ""
                if (
                    _is_table_caption_text(prev_text)
                    or _is_table_caption_text(next_text)
                    or _parse_figure_caption(prev_text) is not None
                    or _parse_figure_caption(next_text) is not None
                    or (prev_pos >= 0 and _paragraph_has_visual_content(paragraphs[parsed[prev_pos]["index"]]))
                    or (next_pos < n and _paragraph_has_visual_content(paragraphs[parsed[next_pos]["index"]]))
                    or (prev_pos >= 0 and _is_formula_paragraph(paragraphs[parsed[prev_pos]["index"]]))
                    or (next_pos < n and _is_formula_paragraph(paragraphs[parsed[next_pos]["index"]]))
                    or (prev_pos >= 0 and _paragraph_has_math(paragraphs[parsed[prev_pos]["index"]]))
                    or (next_pos < n and _paragraph_has_math(paragraphs[parsed[next_pos]["index"]]))
                    or (next_pos < n and parsed[next_pos].get("is_heading"))
                ):
                    # Blank paragraphs around tables/figures are layout
                    # separators introduced by Word, not empty text lines.
                    continue

                next_idx = _next_nonblank_index(i)
                next_entry_index = parsed[next_idx]["index"] if next_idx is not None else None
                previous_entry_index = (
                    parsed[run_start - 1]["index"] if run_start > 0 else None
                )
                next_is_table_caption = (
                    next_entry_index is not None
                    and _parse_table_caption(paragraphs[next_entry_index].text.strip()) is not None
                )
                previous_is_table_caption = (
                    previous_entry_index is not None
                    and _parse_table_caption(paragraphs[previous_entry_index].text.strip()) is not None
                )
                next_is_table_continuation = (
                    next_entry_index is not None
                    and TABLE_CONTINUATION_LOOSE_RE.match(
                        paragraphs[next_entry_index].text.strip()
                    ) is not None
                )
                previous_is_table_continuation = (
                    previous_entry_index is not None
                    and TABLE_CONTINUATION_LOOSE_RE.match(
                        paragraphs[previous_entry_index].text.strip()
                    ) is not None
                )
                next_is_figure = (
                    next_entry_index is not None
                    and (
                        _parse_figure_caption(paragraphs[next_entry_index].text.strip()) is not None
                        or _paragraph_has_visual_content(paragraphs[next_entry_index])
                    )
                )
                previous_is_figure = (
                    previous_entry_index is not None
                    and (
                        _parse_figure_caption(paragraphs[previous_entry_index].text.strip()) is not None
                        or _paragraph_has_visual_content(paragraphs[previous_entry_index])
                    )
                )
                if (
                    parsed[run_start]["index"] in body_skip
                    or next_entry_index in body_skip
                    or previous_entry_index in body_skip
                    or next_is_table_caption
                    or previous_is_table_caption
                    or next_is_table_continuation
                    or previous_is_table_continuation
                    or next_is_figure
                    or previous_is_figure
                ):
                    continue

                next_text = (
                    paragraphs[parsed[next_idx]["index"]].text.strip()
                    if next_idx is not None else ""
                )
                run_len = i - run_start
                first_entry = parsed[run_start]
                if run_len >= 3:
                    # Long runs of empty paragraphs are usually a Google Docs
                    # import/layout artifact rather than stray blank lines.
                    continue

                if next_idx is not None and _is_new_page_worthy_heading(next_text):
                    # Blank lines before a section/structural heading are only
                    # acceptable if the heading already starts a new page via
                    # a real page break / "page break before" setting.
                    if not _starts_new_page(parsed, next_idx):
                        issues.append(Issue(
                            "empty_space", "warning",
                            f"Перед заголовком «{_excerpt(next_text, 60)}» {run_len} пуст. "
                            "абзац(ев): новую страницу нужно начинать разрывом страницы, "
                            "а не пустыми строками.",
                            paragraph_index=first_entry["index"],
                            page_number=first_entry["page_number"],
                            excerpt="",
                        ))
                else:
                    issues.append(Issue(
                        "empty_space", "warning",
                        f"Пустое пространство ({run_len} пуст. абзац{'ев' if run_len != 1 else ''}) "
                        "допускается только непосредственно перед началом нового раздела "
                        "(не подраздела) или структурного элемента (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, "
                        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ, ПРИЛОЖЕНИЕ и т.п.).",
                        paragraph_index=first_entry["index"],
                        page_number=first_entry["page_number"],
                        excerpt="",
                    ))
                continue

            i += 1

    # 15. page_number_footer (document-level, best-effort) -- STO 4.2.1:
    # сквозная нумерация арабскими цифрами в середине нижней части листа,
    # без точки; титульный лист входит в нумерацию, но номер на нём не
    # проставляется.
    if enabled("page_number_footer"):
        try:
            sections = document.sections
            problems = []

            has_page_field = any(_footer_has_page_field(section) for section in sections)
            if not any(_footer_has_center_paragraph(section) for section in sections) and not has_page_field:
                problems.append("не найден центрированный абзац в нижнем колонтитуле")
            if not has_page_field:
                problems.append("не найдено поле номера страницы (PAGE) в нижнем колонтитуле")

            if any(
                p.text.strip().endswith(".")
                for section in sections
                for p in section.footer.paragraphs
                if p.text.strip()
            ):
                problems.append("номер страницы не должен заканчиваться точкой")

            first_section = sections[0]
            shows_on_title_page = False
            if _footer_object_has_page_field(first_section.footer):
                if first_section.different_first_page_header_footer:
                    shows_on_title_page = _footer_object_has_page_field(
                        first_section.first_page_footer
                    )
                else:
                    shows_on_title_page = True
            if shows_on_title_page:
                problems.append(
                    "на титульном листе номер страницы не проставляется"
                )

            for section_idx, section in enumerate(sections):
                pg_num = section._sectPr.find(qn("w:pgNumType"))
                if pg_num is None:
                    continue
                fmt = pg_num.get(qn("w:fmt"))
                start = pg_num.get(qn("w:start"))
                if fmt and fmt != "decimal":
                    problems.append("нумерация должна быть арабскими цифрами")
                if start is not None:
                    try:
                        start_value = int(start)
                    except (TypeError, ValueError):
                        start_value = None
                    if start_value is not None and (section_idx > 0 or start_value != 1):
                        problems.append("нумерация страниц должна быть сквозной")

            if problems:
                unique = []
                for problem in problems:
                    if problem not in unique:
                        unique.append(problem)
                issues.append(Issue(
                    "page_number_footer", "warning",
                    "Проверьте нумерацию страниц: " + "; ".join(unique) + ".",
                    paragraph_index=-1, page_number=None, excerpt="",
                ))
        except Exception:
            issues.append(Issue(
                "page_number_footer", "warning",
                "Не удалось проверить нумерацию страниц в нижнем колонтитуле (доступ к колонтитулу не удался).",
                paragraph_index=-1, page_number=None, excerpt="",
            ))

    # 16. page_size -- the document must be A4 (210 x 297 mm), portrait or
    # landscape. Checked per section, because a landscape section is a
    # legitimate way to place a wide table.
    if enabled("page_size"):
        for section_idx, section in enumerate(document.sections):
            width = section.page_width
            height = section.page_height
            if width is None or height is None:
                continue
            short_mm, long_mm = sorted((width.mm, height.mm))
            if abs(short_mm - 210) > 2 or abs(long_mm - 297) > 2:
                issues.append(Issue(
                    "page_size", "error",
                    f"Секция {section_idx + 1}: формат страницы "
                    f"{short_mm:.0f}×{long_mm:.0f} мм, должен быть А4 (210×297 мм).",
                    paragraph_index=-1, page_number=None, excerpt="",
                ))

    # 17. text_color -- STO 3.2: the text must be black; the template also
    # asks to delete red explanatory text and blue examples before
    # submission. Only explicit RGB colours are checked: theme colours are
    # commonly used by heading/hyperlink styles and cannot be resolved
    # reliably without a theme-aware renderer.
    if enabled("text_color"):
        candidates = [
            (entry["index"], entry["page_number"], paragraph)
            for entry, paragraph in _body_paragraphs(parsed, paragraphs, body_skip)
        ]
        candidates.extend(
            (-1, page_number, paragraph)
            for page_number, paragraph in _table_cell_paragraphs(document, parsed, paragraphs, skip)
        )

        for paragraph_index, page_number, paragraph in candidates:
            colors = []
            for run in paragraph.runs:
                if not run.text.strip():
                    continue
                try:
                    rgb = run.font.color.rgb
                except Exception:
                    rgb = None
                if rgb is None:
                    continue
                hex_value = str(rgb).upper()
                if hex_value == "000000" or _is_near_black(hex_value):
                    continue
                if hex_value not in colors:
                    colors.append(hex_value)
            if colors:
                shown = ", ".join("#" + c for c in colors)
                message = f"Цвет текста должен быть чёрным; обнаружены цвета: {shown}."
                if paragraph_index < 0:
                    message += f" Фрагмент: «{_excerpt(paragraph.text, 40)}»."
                issues.append(Issue(
                    "text_color", "warning", message,
                    paragraph_index=paragraph_index, page_number=page_number,
                    excerpt=_excerpt(paragraph.text),
                ))

    # 18. structural_order -- STO 4.1.1: the structural elements follow a
    # fixed order. Only the relative order of the elements that are present
    # is checked; missing optional elements are not reported.
    if enabled("structural_order"):
        canonical = [
            "РЕФЕРАТ",
            "СОДЕРЖАНИЕ",
            "ОГЛАВЛЕНИЕ",
            "ВВЕДЕНИЕ",
            "ЗАКЛЮЧЕНИЕ",
            "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
            "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
            "ПРИЛОЖЕНИЕ",
        ]
        positions = {}
        for i, entry in enumerate(parsed):
            if entry["index"] in skip:
                continue
            key = _structural_key((entry.get("text") or "").strip().upper())
            if key in canonical and key not in positions:
                positions[key] = i
        ordered = sorted(positions.items(), key=lambda item: item[1])
        highest_rank = -1
        highest_title = None
        for key, idx in ordered:
            rank = canonical.index(key)
            if rank < highest_rank:
                issues.append(Issue(
                    "structural_order", "warning",
                    f"Структурные элементы расположены не по порядку: «{key}» должен "
                    f"располагаться после «{highest_title}».",
                    paragraph_index=idx, page_number=parsed[idx]["page_number"],
                    excerpt=_excerpt(parsed[idx]["text"]),
                ))
            else:
                highest_rank = rank
                highest_title = key

    # 19. table_format -- STO 6.2: the table caption sits above the table,
    # left-aligned and without a paragraph indent ("Таблица N – Название");
    # every table is referenced in the text before it appears; a split table
    # continues under "Продолжение таблицы N"; empty cells are not allowed
    # (a dash is used instead).
    if enabled("table_format"):
        blocks = list(_iter_body_blocks(document))
        paragraph_paths = _paragraph_path_map(paragraphs)
        block_para = []
        last_para_idx = None
        for kind, obj in blocks:
            if kind == "p":
                pid = _paragraph_index(paragraph_paths, obj)
                block_para.append(pid)
                if pid is not None:
                    last_para_idx = pid
            else:
                block_para.append(last_para_idx)

        captions = []
        for bi, (kind, obj) in enumerate(blocks):
            if kind != "p":
                continue
            pid = block_para[bi]
            if pid is None or pid in skip:
                continue
            stripped = parsed[pid]["text"].strip()
            cap = _parse_table_caption(stripped)
            caption_text = stripped
            embedded = False
            if cap is None:
                # A caption may follow a line break inside the same paragraph
                # (Google Docs often joins the preceding sentence and caption).
                for line in reversed([line.strip() for line in stripped.splitlines() if line.strip()]):
                    parsed_caption = _parse_table_caption(line)
                    if parsed_caption is not None:
                        cap = parsed_caption
                        caption_text = line
                        embedded = True
                        break
            if cap is None:
                continue
            captions.append({
                "block": bi,
                "index": pid,
                "paragraph": obj,
                "text": caption_text,
                "cap": cap,
                "embedded": embedded,
            })

        for item in captions:
            paragraph = item["paragraph"]
            cap = item["cap"]
            reasons = []
            if effective_alignment(paragraph) not in (
                None,
                WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.JUSTIFY,
            ):
                reasons.append("название таблицы должно быть выровнено по левому краю")
            indent = effective_first_line_indent(paragraph)
            if not item.get("embedded") and indent is not None and abs(indent) > CM_TOLERANCE:
                reasons.append("название таблицы не должно иметь абзацного отступа")
            if cap["dash"] and cap["dash"] not in ALLOWED_CAPTION_DASHES:
                reasons.append(f"номер и название таблицы должны разделяться тире «{CORRECT_CAPTION_DASH}»")
            title = cap["title"]
            if title:
                if title.endswith("."):
                    reasons.append("название таблицы не должно заканчиваться точкой")
                first_alpha = next((ch for ch in title if ch.isalpha()), None)
                if first_alpha and first_alpha.islower():
                    reasons.append("название таблицы должно начинаться с прописной буквы")
            if _next_table_block(blocks, item["block"]) is None:
                reasons.append("после названия таблицы не найдена таблица")
            if reasons:
                issues.append(Issue(
                    "table_format", "warning",
                    f"Название таблицы «{_excerpt(item['text'], 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=item["index"],
                    page_number=parsed[item["index"]]["page_number"],
                    excerpt=_excerpt(item["text"]),
                ))

        # Numbering: flat ("Таблица 1", "Таблица 2"), by section
        # ("Таблица 2.1") or by appendix ("Таблица А.1").
        by_appendix = {}
        for item in captions:
            by_appendix.setdefault(item["cap"]["appendix_letter"], []).append(item)
        for letter, group in by_appendix.items():
            if any(len(item["cap"]["parts"]) == 2 for item in group):
                by_section = {}
                for item in group:
                    section = item["cap"]["parts"][0] if len(item["cap"]["parts"]) == 2 else None
                    by_section.setdefault(section, []).append(item)
                sequence_groups = list(by_section.values())
            else:
                sequence_groups = [group]

            for sequence_group in sequence_groups:
                expected = 1
                seen = set()
                for item in sequence_group:
                    seq = item["cap"]["parts"][-1]
                    label = _figure_label(item["cap"])
                    if seq in seen:
                        issues.append(Issue(
                            "table_format", "warning",
                            f"Название таблицы «{_excerpt(item['text'], 60)}»: "
                            f"повторяющийся номер таблицы {label}.",
                            paragraph_index=item["index"],
                            page_number=parsed[item["index"]]["page_number"],
                            excerpt=_excerpt(item["text"]),
                        ))
                    elif seq != expected:
                        issues.append(Issue(
                            "table_format", "warning",
                            f"Название таблицы «{_excerpt(item['text'], 60)}»: таблицы должны быть "
                            f"пронумерованы по порядку (ожидался номер {expected}, обнаружен {label}).",
                            paragraph_index=item["index"],
                            page_number=parsed[item["index"]]["page_number"],
                            excerpt=_excerpt(item["text"]),
                        ))
                    seen.add(seq)
                    expected = seq + 1

        # Every table must be referenced in the text before it appears.
        caption_indices = {item["index"] for item in captions}
        for item in captions:
            label = _figure_label(item["cap"])
            ref_re = re.compile(r"\bтаблиц\w*\s+" + re.escape(label) + r"\b", re.IGNORECASE)
            list_ref_re = re.compile(r"\bтаблиц\w*\b", re.IGNORECASE)
            first_ref_idx = None
            for other_entry in parsed:
                other_idx = other_entry["index"]
                if other_idx in skip:
                    continue
                if other_idx in caption_indices and not (
                    item.get("embedded") and other_idx == item["index"]
                ):
                    continue
                other_text = other_entry["text"]
                if item.get("embedded") and other_idx == item["index"]:
                    other_text = other_text.splitlines()[0]
                referenced = ref_re.search(other_text) is not None
                if not referenced:
                    for m in list_ref_re.finditer(other_text):
                        tail = other_text[m.end():m.end() + 100]
                        if re.search(r"(?<![\d.])" + re.escape(label) + r"(?!\d)", tail):
                            referenced = True
                            break
                if referenced:
                    first_ref_idx = other_idx
                    break
            if first_ref_idx is None:
                issues.append(Issue(
                    "table_format", "warning",
                    f"Таблица {label}: в тексте документа нет ссылки на эту таблицу "
                    f"(например, «приведены в таблице {label}»).",
                    paragraph_index=item["index"],
                    page_number=parsed[item["index"]]["page_number"],
                    excerpt=_excerpt(item["text"]),
                ))
            elif first_ref_idx > item["index"]:
                issues.append(Issue(
                    "table_format", "warning",
                    f"Таблица {label}: ссылка на таблицу должна стоять в тексте до самой таблицы.",
                    paragraph_index=item["index"],
                    page_number=parsed[item["index"]]["page_number"],
                    excerpt=_excerpt(item["text"]),
                ))

        table_labels = {}
        table_by_label = {}
        for item in captions:
            table_block = _next_table_block(blocks, item["block"])
            if table_block is not None:
                label = _figure_label(item["cap"])
                table_labels[table_block] = label
                table_by_label[label] = table_block

        # "Продолжение таблицы N" captions: left, no indent, no name/dot,
        # immediately followed by the rest of the table, and with the header
        # repeated (or the columns numbered) in the continuation.
        for bi, (kind, obj) in enumerate(blocks):
            if kind != "p":
                continue
            pid = block_para[bi]
            if pid is None or pid in skip:
                continue
            stripped = obj.text.strip()
            if not TABLE_CONTINUATION_LOOSE_RE.match(stripped):
                continue
            reasons = []
            m = TABLE_CONTINUATION_RE.match(stripped)
            if m is None:
                reasons.append("строка продолжения должна иметь вид «Продолжение таблицы N» без названия")
            elif m.group("dot"):
                reasons.append("после номера таблицы не должно быть точки")
            if effective_alignment(obj) not in (
                None,
                WD_ALIGN_PARAGRAPH.LEFT,
                WD_ALIGN_PARAGRAPH.JUSTIFY,
            ):
                reasons.append("строка продолжения должна быть выровнена по левому краю")
            indent = effective_first_line_indent(obj)
            if indent is not None and abs(indent) > CM_TOLERANCE:
                reasons.append("строка продолжения не должна иметь абзацного отступа")
            next_table_block = _next_table_block(blocks, bi)
            if next_table_block is None:
                reasons.append("после строки продолжения не найдена таблица")
            elif m is not None:
                continuation_table = blocks[next_table_block][1]
                original_block = table_by_label.get(m.group("num"))
                repeated = _has_repeat_header(continuation_table)
                if not repeated and original_block is not None:
                    continuation_rows = _row_texts(continuation_table)
                    original_rows = _row_texts(blocks[original_block][1])
                    repeated = bool(
                        continuation_rows
                        and original_rows
                        and continuation_rows[0] == original_rows[0]
                    )
                if not repeated:
                    continuation_rows = _row_texts(continuation_table)
                    if continuation_rows and _row_is_numeric(continuation_rows[0]):
                        repeated = True
                if not repeated:
                    continuation_rows = _row_texts(continuation_table)
                    for previous_bi in range(bi - 1, -1, -1):
                        if blocks[previous_bi][0] == "tbl":
                            previous_rows = _row_texts(blocks[previous_bi][1])
                            if (
                                continuation_rows
                                and previous_rows
                                and continuation_rows[0] == previous_rows[0]
                            ):
                                repeated = True
                            break
                if not repeated:
                    reasons.append(
                        "в продолжении таблицы головка не повторена и графы не пронумерованы"
                    )
            if reasons:
                issues.append(Issue(
                    "table_format", "warning",
                    f"Строка «{_excerpt(stripped, 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=pid, page_number=parsed[pid]["page_number"],
                    excerpt=_excerpt(stripped),
                ))

        # Empty cells: a dash is required instead.
        for bi, (kind, obj) in enumerate(blocks):
            if kind != "tbl":
                continue
            pid = block_para[bi]
            if pid is not None and pid in skip:
                continue
            unique_cells = list(_unique_table_cells(obj))
            if _is_layout_table(obj):
                # A 1x3 layout table with one "(1)" cell is a formula/object
                # container, not a data table.
                continue
            empty_cells = [
                (row + 1, col + 1)
                for row, col, cell in unique_cells
                if _cell_is_empty(cell)
            ]
            if empty_cells:
                label = table_labels.get(bi)
                if not label:
                    # A table used as a text/layout container has no caption;
                    # don't report its empty cells as a data-table defect.
                    continue
                where = f"Таблица {label}"
                first = empty_cells[0]
                issues.append(Issue(
                    "table_format", "warning",
                    f"{where}: {len(empty_cells)} пустых ячеек (например, строка {first[0]}, "
                    f"графа {first[1]}); пустая ячейка должна содержать прочерк.",
                    paragraph_index=pid if pid is not None else -1,
                    page_number=parsed[pid]["page_number"] if pid is not None else None,
                    excerpt="",
                ))

        # Header row: capital first letter, no trailing dot. "№ п/п" and
        # purely numeric headers are skipped (they are common and valid).
        for bi, (kind, obj) in enumerate(blocks):
            if kind != "tbl" or bi not in table_labels:
                continue
            pid = block_para[bi]
            if pid is not None and pid in skip:
                continue
            header_cells = _row_texts(obj)
            if header_cells and re.match(r"(?i)^[а-яё]\)\s", header_cells[0]):
                # "а) Время записи" -- a subtable label spanning the row, not
                # a column header.
                continue
            bad_columns = []
            for column, text in enumerate(header_cells, start=1):
                if not text or text.startswith("№"):
                    continue
                if text[0].isdigit():
                    # "95-й процентиль", "3σ" etc. are valid technical headers.
                    continue
                if text.startswith((",", ";", ":")):
                    # Header cell contains a formula object; only its unit text
                    # (", %", ", п.п.") is exposed by python-docx.
                    continue
                first_alpha = next((ch for ch in text if ch.isalpha()), None)
                if first_alpha is None:
                    continue
                first_token = text.split()[0] if text.split() else ""
                camel_brand = bool(
                    first_token
                    and first_token[0].islower()
                    and any(ch.isupper() for ch in first_token[1:])
                )
                # Mathematical/technical column designations ("p", "W_q", "N")
                # are legitimately written in Latin lowercase.
                symbol_header = bool(
                    re.fullmatch(r"[^\u0400-\u04FF]{1,20}", text)
                    or re.match(r"^[^\u0400-\u04FF]", text)
                    or re.match(r"^[A-Za-z][A-Za-z0-9_-]*\d", text)
                )
                abbrev_end = bool(re.search(
                    r"(?:^|\s)(?:п\.\s*п\.|т\.\s*[дпе]\.|гг?\.|с\.|рис\.|табл\.|им\.)$",
                    text, re.IGNORECASE,
                ))
                if (
                    first_alpha.islower() and not camel_brand and not symbol_header
                ) or (text.endswith(".") and not abbrev_end):
                    bad_columns.append(column)
            if bad_columns:
                columns = ", ".join(str(column) for column in bad_columns)
                issues.append(Issue(
                    "table_format", "warning",
                    f"Таблица {table_labels[bi]}: заголовки граф пишутся с прописной буквы "
                    f"и без точки в конце (проверьте графы {columns}).",
                    paragraph_index=pid if pid is not None else -1,
                    page_number=parsed[pid]["page_number"] if pid is not None else None,
                    excerpt="",
                ))

    # 20. formula_format -- STO 6.3: the formula is a separate centred line
    # with a free line above and below, numbered "(N)" at the end, referenced
    # in the text before it, explained under "где" without a colon, typed in
    # the Word equation editor, and without "*"/"•" multiplication signs.
    if enabled("formula_format"):
        formulas = [
            (entry, paragraphs[entry["index"]])
            for entry in parsed
            if entry["index"] in formula_indices
        ]

        def _space_pt(value):
            try:
                return value.pt if value is not None else 0
            except Exception:
                return 0

        numbered_formulas = []
        for entry, paragraph in formulas:
            idx = entry["index"]
            text = paragraph.text.strip()
            if _is_table_caption_text(text) or _parse_figure_caption(text) is not None:
                continue
            # An OMML equation has no plain text in paragraph.text; alignment
            # and spacing checks based on text/paragraph formatting are not
            # reliable for it and produce empty "Формула «»" findings. The
            # formula itself is still visible in Word, so skip this case.
            if not text and paragraph._p.findall(f".//{qn('m:oMath')}"):
                continue
            reasons = []
            number = _formula_number(text)
            alignment = effective_alignment(paragraph)
            # A line with tab stops, a number and an equation object is the
            # usual Word way to centre the formula and put "(N)" at the right
            # edge; the paragraph alignment itself can be right or justified.
            centered = alignment == WD_ALIGN_PARAGRAPH.CENTER or (
                number is not None
                and (
                    "\t" in paragraph.text
                    or (alignment == WD_ALIGN_PARAGRAPH.RIGHT and _paragraph_has_math(paragraph))
                )
            )
            if not centered:
                reasons.append("формула должна быть выровнена по центру")

            previous_is_blank = idx > 0 and _is_blank_for_empty_space(paragraphs[idx - 1])
            next_is_blank = (
                idx + 1 < len(paragraphs)
                and _is_blank_for_empty_space(paragraphs[idx + 1])
            )
            at_page_start = _starts_new_page(parsed, idx)
            next_starts_new_page = (
                idx + 1 < len(parsed) and _starts_new_page(parsed, idx + 1)
            )
            # Blank-line spacing around formulas is a template recommendation;
            # Word/Google Docs frequently represent it via paragraph spacing
            # that python-docx cannot resolve reliably. Don't flag it here.

            if re.search(
                r"(?<=[0-9A-Za-zА-Яа-я])\s*[*•]\s*(?=[0-9A-Za-zА-Я(])",
                text,
            ):
                reasons.append("знаки умножения «*» и «•» не применяются")

            if not _paragraph_has_math(paragraph) and "=" in text:
                reasons.append("формула должна быть набрана в редакторе формул Word")

            if number is None and re.search(r"\d\s*\)\s*$", text):
                reasons.append("номер формулы должен быть в круглых скобках, например «(1)»")
            elif number is not None:
                numbered_formulas.append((entry, paragraph, number))

            if reasons:
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Формула «{_excerpt(text, 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

        # Sequential numbering for flat "(1)", "(2)", ... (section/appendix
        # numbering is not sequence-checked here).
        expected = 1
        seen_numbers = set()
        for entry, paragraph, number in numbered_formulas:
            if not number.isdigit():
                continue
            seq = int(number)
            if seq in seen_numbers:
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Формула «{_excerpt(paragraph.text.strip(), 60)}»: "
                    f"повторяющийся номер формулы ({number}).",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))
            elif seq != expected:
                if seq > expected:
                    missing = (
                        str(expected) if seq == expected + 1
                        else f"{expected}–{seq - 1}"
                    )
                    detail = (
                        f"пропущены номера формул {missing} "
                        f"(обнаружена формула {number})."
                    )
                else:
                    detail = (
                        f"нарушен порядок нумерации (ожидался номер {expected}, "
                        f"обнаружен {number})."
                    )
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Формула «{_excerpt(paragraph.text.strip(), 60)}»: " + detail,
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))
            seen_numbers.add(seq)
            expected = seq + 1

        # Every numbered formula must be referenced before it appears. A
        # reference can be "по формуле (4)" or just "(4)" ("матрицей (4)").
        for entry, paragraph, number in numbered_formulas:
            ref_re = re.compile(
                r"(?:формул\w*\s*\(?\s*" + re.escape(number) + r"\s*\)?"
                r"|\(\s*" + re.escape(number) + r"\s*\))",
                re.IGNORECASE,
            )
            first_ref_idx = None
            for other_entry in parsed:
                other_idx = other_entry["index"]
                if other_idx in formula_indices or other_idx in skip:
                    continue
                if ref_re.search(other_entry["text"]):
                    first_ref_idx = other_idx
                    break
            if first_ref_idx is None:
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Формула ({number}): в тексте нет ссылки на эту формулу "
                    f"(например, «по формуле ({number})»).",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))
            elif first_ref_idx > entry["index"]:
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Формула ({number}): ссылка должна стоять в тексте до формулы.",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(paragraph.text),
                ))

        # "где ..." explanations: no colon, no "*"/"•", directly after a formula.
        for i, entry in enumerate(parsed):
            idx = entry["index"]
            if idx in skip:
                continue
            paragraph = paragraphs[idx]
            text = paragraph.text.strip()
            if not WHERE_RE.match(text):
                continue
            reasons = []
            if ":" in text[:40]:
                reasons.append("после «где» не ставится двоеточие")
            if re.search(
                r"(?<=[0-9A-Za-zА-Яа-я])\s*[*•]\s*(?=[0-9A-Za-zА-Я(])",
                text,
            ):
                reasons.append("знаки умножения «*» и «•» не применяются")
            j = i - 1
            while j >= 0:
                prev_index = parsed[j]["index"]
                if (
                    prev_index in formula_indices
                    or _paragraph_has_math(paragraphs[prev_index])
                    or _paragraph_has_visual_content(paragraphs[prev_index])
                ):
                    break
                if not _is_blank_for_empty_space(paragraphs[prev_index]):
                    break
                j -= 1
            # Placement of "где" explanations depends on whether the formula
            # is an OMML object, image, table or plain text; this cannot be
            # resolved reliably, so don't report it here.
            if reasons:
                issues.append(Issue(
                    "formula_format", "warning",
                    f"Пояснения «{_excerpt(text, 60)}»: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(text),
                ))

    # 21. referat_format -- STO 5.3: the referat goes after the assignment and
    # before the contents, is not listed in the contents, starts with the
    # volume line, then 5-15 upper-case keywords, then the abstract text
    # (no more than 850 characters).
    if enabled("referat_format"):
        zone = _structural_zone(parsed, "РЕФЕРАТ")
        if zone is None:
            issues.append(Issue(
                "referat_format", "warning",
                "Не найден обязательный структурный элемент «РЕФЕРАТ».",
                paragraph_index=-1, page_number=None, excerpt="",
            ))
        else:
            start, end = zone
            heading_entry = parsed[start]
            toc_zone = _structural_zone(parsed, "СОДЕРЖАНИЕ") or _structural_zone(parsed, "ОГЛАВЛЕНИЕ")
            if toc_zone is not None:
                if toc_zone[0] < start:
                    issues.append(Issue(
                        "referat_format", "warning",
                        "Реферат должен располагаться после задания и перед содержанием.",
                        paragraph_index=start, page_number=heading_entry["page_number"],
                        excerpt=_excerpt(parsed[start]["text"]),
                    ))
                listed_in_toc = any(
                    "реферат" in (parsed[j].get("text") or "").lower()
                    for j in range(toc_zone[0] + 1, toc_zone[1])
                )
                if listed_in_toc:
                    issues.append(Issue(
                        "referat_format", "warning",
                        "Реферат не включается в содержание.",
                        paragraph_index=start, page_number=heading_entry["page_number"],
                        excerpt=_excerpt(parsed[start]["text"]),
                    ))

            body_entries = [
                (parsed[j], paragraphs[parsed[j]["index"]])
                for j in range(start + 1, end)
                if paragraphs[parsed[j]["index"]].text.strip()
            ]

            volume_entry = body_entries[0] if body_entries else None
            volume_text = volume_entry[0]["text"].strip() if volume_entry else ""
            volume_ok = bool(volume_text and _looks_like_volume_line(volume_text))
            if (
                volume_text
                and not volume_ok
                and "рис" not in volume_text.lower()
                and not any(_parse_figure_caption(e["text"].strip()) for e in parsed)
            ):
                # A report with no figures may omit "0 рисунков" in the volume
                # line; the remaining counts must still be present.
                volume_ok = _looks_like_volume_line(volume_text + " 0 рисунков")
            if not volume_ok:
                issues.append(Issue(
                    "referat_format", "warning",
                    "В реферате нет первой строки со сведениями об объёме "
                    "(количество страниц, рисунков, таблиц и источников).",
                    paragraph_index=start, page_number=heading_entry["page_number"],
                    excerpt=_excerpt(paragraphs[start].text),
                ))

            keywords_entry = next(
                ((e, p) for e, p in body_entries if KEYWORDS_RE.match(p.text.strip())),
                None,
            )
            if keywords_entry is None:
                # The template example has no "Ключевые слова:" label: it is
                # just an uppercase comma-separated line after the volume line.
                for candidate in body_entries[1:4]:
                    if _looks_like_keywords(candidate[1].text):
                        keywords_entry = candidate
                        break
            if keywords_entry is None:
                issues.append(Issue(
                    "referat_format", "warning",
                    "В реферате не найдены ключевые слова (строка прописными буквами через запятую).",
                    paragraph_index=start, page_number=heading_entry["page_number"],
                    excerpt=_excerpt(paragraphs[start].text),
                ))
            else:
                kw_entry, kw_paragraph = keywords_entry
                kw_text = kw_paragraph.text.strip()
                content = KEYWORDS_RE.sub("", kw_text).strip()
                items = [item.strip() for item in re.split(r"[,;]", content) if item.strip()]
                reasons = []
                if not (5 <= len(items) <= 15):
                    reasons.append(
                        f"ключевых слов должно быть от 5 до 15 (обнаружено {len(items)})"
                    )
                if any(
                    any(ch.islower() for ch in item)
                    and not any(ch.isupper() and ch.isascii() for ch in item)
                    for item in items
                ):
                    reasons.append("ключевые слова печатаются прописными буквами")
                if kw_text.rstrip().endswith("."):
                    reasons.append("точка в конце перечня ключевых слов не ставится")
                if SOFT_HYPHEN in kw_text:
                    reasons.append("переносы слов в ключевых словах не допускаются")
                indent = effective_first_line_indent(kw_paragraph)
                if indent is None:
                    reasons.append("ключевые слова печатаются с абзацного отступа 1.25 см")
                elif abs(indent - EXPECTED_INDENT) > INDENT_TOLERANCE:
                    reasons.append(
                        f"абзацный отступ ключевых слов должен быть 1.25 см, "
                        f"обнаружено {round(indent / Cm(1), 2)} см"
                    )
                if reasons:
                    issues.append(Issue(
                        "referat_format", "warning",
                        f"Ключевые слова «{_excerpt(kw_text, 60)}»: " + "; ".join(reasons) + ".",
                        paragraph_index=kw_entry["index"],
                        page_number=kw_entry["page_number"],
                        excerpt=_excerpt(kw_text),
                    ))

            excluded_indices = {
                entry["index"] for entry, _ in body_entries[:1]
            }
            if keywords_entry is not None:
                excluded_indices.add(keywords_entry[0]["index"])
            abstract_text = " ".join(
                paragraph.text.strip()
                for entry, paragraph in body_entries
                if entry["index"] not in excluded_indices
            )
            if len(abstract_text) > 850:
                if len(abstract_text) <= 1500:
                    issues.append(Issue(
                        "referat_format", "warning",
                        f"Текст реферата занимает {len(abstract_text)} знаков, "
                        "рекомендуемый объём — не более 850 знаков; объём до 1500 знаков "
                        "— работа принимается с предупреждением.",
                        paragraph_index=start, page_number=heading_entry["page_number"],
                        excerpt=_excerpt(abstract_text, 60),
                    ))
                else:
                    issues.append(Issue(
                        "referat_format", "warning",
                        f"Текст реферата занимает {len(abstract_text)} знаков, "
                        "это больше 1500 знаков — реферат нужно сократить.",
                        paragraph_index=start, page_number=heading_entry["page_number"],
                        excerpt=_excerpt(abstract_text, 60),
                    ))

    # 22. source_format -- STO 5.9/6.4: numbered bibliography entries, Arabic
    # numerals without a dot, in-text [3] / [10, с. 96] references, sources
    # numbered in order of first mention, and at least one source from the
    # last five years.
    if enabled("source_format"):
        zone = _structural_zone(parsed, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
        if zone is None:
            issues.append(Issue(
                "source_format", "warning",
                "Не найден структурный элемент «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ».",
                paragraph_index=-1, page_number=None, excerpt="",
            ))
        else:
            start, end = zone
            entries = []
            for j in range(start + 1, end):
                raw = parsed[j]["text"].strip()
                if not raw:
                    continue
                lines = [line.strip() for line in raw.splitlines() if line.strip()]
                numbered = [line for line in lines if re.match(r"^\d+[.)]?\s+\S", line)]
                if len(numbered) >= 2:
                    for line in numbered:
                        entries.append(({**parsed[j], "text": line}, line))
                else:
                    entries.append((parsed[j], raw))
            if not entries:
                issues.append(Issue(
                    "source_format", "warning",
                    "Список использованных источников пуст.",
                    paragraph_index=start, page_number=parsed[start]["page_number"],
                    excerpt=_excerpt(parsed[start]["text"]),
                ))

            numbers = {}
            expected = 1
            years = []
            ordinal = 0
            for entry, text in entries:
                if re.match(r"^(?:https?://|www\.|doi:|URL:)", text, re.IGNORECASE):
                    # A URL/DOI line is a continuation of the previous source,
                    # not a separate bibliography entry.
                    continue
                ordinal += 1
                m = SOURCE_ENTRY_RE.match(text)
                auto_numbered = False
                if not m:
                    # Word can generate the source numbers itself; then the
                    # text has no leading number and the list uses numPr.
                    if _get_numpr(paragraphs[entry["index"]]) is not None and (
                        SOURCE_YEAR_RE.search(text)
                        or "[Текст]" in text
                        or "//" in text
                    ):
                        number = ordinal
                        auto_numbered = True
                    else:
                        # A paragraph without a number is only treated as a
                        # malformed source if it actually looks bibliographic;
                        # otherwise it's an instruction/example line.
                        if (
                            SOURCE_YEAR_RE.search(text)
                            or "[Текст]" in text
                            or "//" in text
                        ):
                            issues.append(Issue(
                                "source_format", "warning",
                                f"Источник «{_excerpt(text, 60)}» должен начинаться с порядкового номера.",
                                paragraph_index=entry["index"], page_number=entry["page_number"],
                                excerpt=_excerpt(text),
                            ))
                        continue
                else:
                    number = int(m.group("num"))
                if m is not None and m.group("sep"):
                    issues.append(Issue(
                        "source_format", "warning",
                        f"Источник «{_excerpt(text, 60)}»: номер источника пишется без точки.",
                        paragraph_index=entry["index"], page_number=entry["page_number"],
                        excerpt=_excerpt(text),
                    ))
                if not auto_numbered and number in numbers:
                    issues.append(Issue(
                        "source_format", "warning",
                        f"Источник «{_excerpt(text, 60)}»: повторяющийся номер {number}.",
                        paragraph_index=entry["index"], page_number=entry["page_number"],
                        excerpt=_excerpt(text),
                    ))
                elif not auto_numbered and number != expected:
                    issues.append(Issue(
                        "source_format", "warning",
                        f"Источник «{_excerpt(text, 60)}»: источники должны быть "
                        f"пронумерованы по порядку (ожидался номер {expected}, обнаружен {number}).",
                        paragraph_index=entry["index"], page_number=entry["page_number"],
                        excerpt=_excerpt(text),
                    ))
                numbers[number] = text
                expected = number + 1

                year_match = SOURCE_YEAR_RE.search(text)
                if year_match:
                    years.append(int(year_match.group(0)))
                else:
                    issues.append(Issue(
                        "source_format", "warning",
                        f"Источник «{_excerpt(text, 60)}»: не указан год издания.",
                        paragraph_index=entry["index"], page_number=entry["page_number"],
                        excerpt=_excerpt(text),
                    ))

                # Bibliography entries are usually hung from the left margin;
                # a red-line indent is not required by the template. Their
                # numbering and hanging indent must not be reported as a
                # missing first-line indent.

            references = []
            paragraph_paths = _paragraph_path_map(paragraphs)
            last_para_idx = None
            for kind, obj in _iter_body_blocks(document):
                if kind == "p":
                    idx = _paragraph_index(paragraph_paths, obj)
                    if idx is None:
                        continue
                    last_para_idx = idx
                    if idx in skip or start <= idx < end:
                        continue
                    text = parsed[idx]["text"]
                else:
                    idx = last_para_idx
                    if idx is None or idx in skip or start <= idx < end:
                        continue
                    text = " ".join(
                        cell.text for row in obj.rows for cell in row.cells
                    )
                for number in _source_reference_numbers(text):
                    references.append((idx, number))

            referenced = {number for _, number in references}
            if entries and not references:
                issues.append(Issue(
                    "source_format", "warning",
                    "В тексте нет ссылок на список использованных источников "
                    "(например, «[3]» или «[10, с. 96]»).",
                    paragraph_index=start, page_number=parsed[start]["page_number"],
                    excerpt=_excerpt(parsed[start]["text"]),
                ))
            else:
                unreferenced = sorted(number for number in numbers if number not in referenced)
                if unreferenced:
                    issues.append(Issue(
                        "source_format", "warning",
                        "В тексте нет ссылок на источники: "
                        + ", ".join(f"[{number}]" for number in unreferenced) + ".",
                        paragraph_index=start, page_number=parsed[start]["page_number"],
                        excerpt=_excerpt(parsed[start]["text"]),
                    ))
                missing = sorted(number for number in referenced if number not in numbers)
                if missing:
                    issues.append(Issue(
                        "source_format", "warning",
                        "В тексте есть ссылки на отсутствующие источники: "
                        + ", ".join(f"[{number}]" for number in missing) + ".",
                        paragraph_index=-1, page_number=None, excerpt="",
                    ))
                seen = set()
                highest = 0
                for idx, number in references:
                    if number in seen:
                        continue
                    if number < highest:
                        issues.append(Issue(
                            "source_format", "warning",
                            f"Источник [{number}] впервые упомянут после источника [{highest}], "
                            "а источники нумеруются в порядке первого упоминания.",
                            paragraph_index=idx,
                            page_number=parsed[idx]["page_number"],
                            excerpt=_excerpt(parsed[idx]["text"]),
                        ))
                    seen.add(number)
                    highest = max(highest, number)

            current_year = datetime.date.today().year
            if years and not any(year >= current_year - 5 for year in years):
                issues.append(Issue(
                    "source_format", "warning",
                    "Среди источников нет публикаций за последние 5 лет "
                    f"(после {current_year - 5} года).",
                    paragraph_index=start, page_number=parsed[start]["page_number"],
                    excerpt=_excerpt(parsed[start]["text"]),
                ))

    # 23. appendix_format -- STO 5.10: appendix letter (А, Б, В... without
    # Ё, З, Й, О, Ч, Ъ, Ы, Ь), a centred title below the heading, a reference
    # in the text, and appendices referenced in their order.
    if enabled("appendix_format"):
        appendices = []
        for i, entry in enumerate(parsed):
            if entry["index"] in skip:
                continue
            m = APPENDIX_HEADING_RE.match((entry.get("text") or "").strip().upper())
            if m:
                appendices.append((i, entry, m.group("letter")))

        previous_position = -1
        reference_positions = []
        for i, entry, letter in appendices:
            idx = entry["index"]
            reasons = []

            if letter in APPENDIX_FORBIDDEN:
                reasons.append(f"буква «{letter}» не используется для обозначения приложений")
            elif letter in APPENDIX_LETTERS:
                position = APPENDIX_LETTERS.index(letter)
                if position <= previous_position:
                    reasons.append("приложения обозначаются по порядку: А, Б, В, …")
                previous_position = max(previous_position, position)
            else:
                reasons.append(f"буква «{letter}» не используется для обозначения приложений")

            if effective_alignment(paragraphs[idx]) != WD_ALIGN_PARAGRAPH.CENTER:
                reasons.append("заголовок приложения должен быть выровнен по центру")

            j = i + 1
            while j < len(parsed) and not (parsed[j].get("text") or "").strip():
                j += 1
            next_text = (parsed[j].get("text") or "").strip() if j < len(parsed) else ""
            # A table/figure caption immediately under "ПРИЛОЖЕНИЕ А" is not
            # the appendix title: for a table appendix the caption itself is
            # left-aligned, and the appendix heading is checked separately.
            next_is_caption = (
                _parse_table_caption(next_text) is not None
                or _parse_figure_caption(next_text) is not None
                or TABLE_CONTINUATION_LOOSE_RE.match(next_text) is not None
            )
            if next_is_caption:
                pass
            elif (
                j >= len(parsed)
                or _structural_key(next_text.upper()) is not None
            ):
                reasons.append("после строки «ПРИЛОЖЕНИЕ …» должен быть заголовок приложения")

            ref_re = re.compile(
                r"приложени\w*\s+" + re.escape(letter) + r"\b",
                re.IGNORECASE,
            )
            first_ref_idx = None
            for other_entry in parsed:
                other_idx = other_entry["index"]
                if other_idx >= idx:
                    break
                if other_idx in skip:
                    continue
                if ref_re.search(other_entry["text"]):
                    first_ref_idx = other_idx
                    break
            if first_ref_idx is None:
                reasons.append(f"в тексте нет ссылки на приложение {letter}")
            else:
                order = APPENDIX_LETTERS.index(letter) if letter in APPENDIX_LETTERS else 999
                reference_positions.append((order, first_ref_idx, entry, letter))

            if reasons:
                issues.append(Issue(
                    "appendix_format", "warning",
                    f"Приложение {letter}: " + "; ".join(reasons) + ".",
                    paragraph_index=idx, page_number=entry["page_number"],
                    excerpt=_excerpt(entry["text"]),
                ))

        highest_ref = -1
        for _, first_ref_idx, entry, letter in sorted(reference_positions):
            if first_ref_idx < highest_ref:
                issues.append(Issue(
                    "appendix_format", "warning",
                    f"Ссылки на приложения должны идти в порядке приложений "
                    f"(приложение {letter} упомянуто раньше предыдущего).",
                    paragraph_index=entry["index"], page_number=entry["page_number"],
                    excerpt=_excerpt(entry["text"]),
                ))
            highest_ref = max(highest_ref, first_ref_idx)

    # 24. definitions_format -- STO 5.8: abbreviations and symbols are listed
    # one per line in alphabetical order, the expansion separated by a dash.
    if enabled("definitions_format"):
        zone = _structural_zone(parsed, "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ")
        if zone is not None:
            start, end = zone
            entries = [
                (parsed[j], parsed[j]["text"].strip())
                for j in range(start + 1, end)
                if parsed[j]["text"].strip()
            ]
            previous_rank = {"cyr": None, "lat": None}
            for entry, text in entries:
                m = DEFINITION_ENTRY_RE.match(text)
                if not m:
                    if text.endswith(":"):
                        previous_rank = {"cyr": None, "lat": None}
                    if DEFINITION_BAD_SEPARATOR_RE.match(text):
                        issues.append(Issue(
                            "definitions_format", "warning",
                            f"Запись «{_excerpt(text, 60)}»: расшифровка отделяется тире «-», а не двоеточием.",
                            paragraph_index=entry["index"], page_number=entry["page_number"],
                            excerpt=_excerpt(text),
                        ))
                    continue
                term = m.group("term").strip()
                first = term[0]
                group = "cyr" if first in CYRILLIC_ORDER else "lat"
                rank = (
                    CYRILLIC_ORDER.index(first)
                    if group == "cyr" else ord(first.lower())
                )
                if previous_rank[group] is not None and rank < previous_rank[group]:
                    issues.append(Issue(
                        "definitions_format", "warning",
                        f"Запись «{_excerpt(text, 60)}»: сокращения располагаются "
                        "в алфавитном порядке.",
                        paragraph_index=entry["index"], page_number=entry["page_number"],
                        excerpt=_excerpt(text),
                    ))
                previous_rank[group] = rank

    # 25. toc_field -- the contents must be a Word TOC field so it can be
    # updated ("Обновить поле") instead of a hand-typed list.
    if enabled("toc_field"):
        toc_zone = _structural_zone(parsed, "СОДЕРЖАНИЕ") or _structural_zone(parsed, "ОГЛАВЛЕНИЕ")
        if toc_zone is not None and not _has_toc_field(document):
            start = toc_zone[0]
            issues.append(Issue(
                "toc_field", "warning",
                "Содержание должно быть полем TOC Word, чтобы обновляться автоматически "
                "(«Обновить поле» → «Обновить целиком»).",
                paragraph_index=start, page_number=parsed[start]["page_number"],
                excerpt=_excerpt(parsed[start]["text"]),
            ))

    # 26. document_volume -- the assignment requires at least 25 pages of the
    # descriptive part. Reported as info because the fallback page count is
    # approximate when LibreOffice is not available.
    if enabled("document_volume"):
        page_count = compute_page_count(parsed)
        metadata_pages = _metadata_page_count(document)
        # The heuristic undercounts documents without LibreOffice; Word's
        # app.xml <Pages> is a useful second estimate. Use the larger one so
        # a short heuristic doesn't produce a false "too short" finding.
        effective_pages = max(page_count, metadata_pages or 0)
        if pdf_path:
            try:
                import fitz
                with fitz.open(pdf_path) as rendered_pdf:
                    effective_pages = max(effective_pages, rendered_pdf.page_count)
            except Exception:
                pass
        word_count = sum(len(paragraph.text.split()) for paragraph in document.paragraphs)
        # The heuristic page counter undercounts long flowing documents (for
        # example, a 56-page report can look like 15 pages when Word inserts
        # few explicit page breaks). A large word count proves the document is
        # not actually a 15-page short report, so don't emit a false volume
        # warning in that case.
        if effective_pages < 25 and word_count < 5000:
            issues.append(Issue(
                "document_volume", "info",
                f"Объём документа — {effective_pages} с., требуется не менее 25 с. "
                "описательной части.",
                paragraph_index=-1, page_number=None, excerpt="",
            ))

    # 27. visual_empty_space -- large blank areas at the bottom of pages in
    # the middle of a section (e.g. a figure/table moved to the next page).
    # Needs a rendered PDF; silently skipped when no source path/PDF is given
    # or LibreOffice/PyMuPDF is unavailable.
    if enabled("visual_empty_space") and (source_path or pdf_path):
        try:
            from .visual_layout import find_visual_empty_spaces
            visual_findings = find_visual_empty_spaces(
                docx_path=source_path,
                pdf_path=pdf_path,
                parsed_paragraphs=parsed,
            )
            for finding in visual_findings:
                issues.append(Issue(
                    "visual_empty_space", "warning",
                    finding["message"],
                    paragraph_index=finding.get("paragraph_index", -1),
                    page_number=finding.get("page_number"),
                    excerpt=finding.get("excerpt", ""),
                ))
        except Exception:
            # Visual layout checking is auxiliary and must not break checks.
            pass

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
