# -*- coding: utf-8 -*-
"""Detect large blank areas at the bottom of pages in the main body.

python-docx cannot calculate layout, so the existing ``empty_space`` rule only
sees blank paragraphs and explicit page breaks.  This module renders the .docx
to PDF with LibreOffice and inspects the real page geometry with PyMuPDF.  It
reports pages in the descriptive part (ВВЕДЕНИЕ .. before СПИСОК ИСПОЛЬЗОВАННЫХ
ИСТОЧНИКОВ) where a large part of the bottom of the page is empty while the
next page continues the same section.  Empty space before a new top-level
section/structural element is legitimate and is ignored.

The rule is auxiliary: if LibreOffice / PyMuPDF are unavailable, or the PDF
cannot be produced, it silently returns no findings.
"""

import contextlib
import os
import re
import tempfile

from .pdf_pagination import convert_docx_to_pdf

# A page is considered to have objectionable empty space when at least 20% of
# its height at the bottom is empty (and at least 140 pt on A4).
MIN_GAP_RATIO = 0.20
MIN_GAP_POINTS = 140.0

_FOOTER_ZONE_RATIO = 0.90
_TOP_LEVEL_RE = re.compile(
    r"^(?:\d+\s+[A-ZА-ЯЁ]|ВВЕДЕНИЕ$|ЗАКЛЮЧЕНИЕ$|СПИСОК\s+ИСПОЛЬЗОВАННЫХ|"
    r"ОПРЕДЕЛЕНИЯ,\s*ОБОЗНАЧЕНИЯ|ПРИЛОЖЕНИЕ\b|APPENDIX\b|REFERENCES\b)"
)
_SUBSECTION_RE = re.compile(r"^(\d+\.\d+)\s+\S")


def _page_lines(page):
    return [
        " ".join(line.split())
        for line in page.get_text("text", sort=True).splitlines()
        if line.strip()
    ]


def _is_heading_line(lines, prefix):
    """Match a real heading line, not a TOC entry with page number."""
    for line in lines:
        up = line.upper().strip()
        if up == prefix or (
            up.startswith(prefix)
            and not re.search(r"\d", up[len(prefix):])
            and ".." not in up
            and len(line) <= 120
        ):
            return True
    return False


def _find_main_range(doc):
    """Return (first_page_idx, end_exclusive_idx) of the descriptive part."""
    intro = None
    sources = None
    for i, page in enumerate(doc):
        lines = _page_lines(page)
        if intro is None and _is_heading_line(lines, "ВВЕДЕНИЕ"):
            intro = i
        if intro is not None and i > intro and sources is None:
            if _is_heading_line(lines, "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"):
                sources = i
                break
            if _is_heading_line(lines, "СПИСОК ЛИТЕРАТУРЫ"):
                sources = i
                break
    if intro is None:
        return None
    if sources is None:
        # fallback: stop before the first appendix
        for i in range(intro + 1, len(doc)):
            if _is_heading_line(_page_lines(doc[i]), "ПРИЛОЖЕНИЕ"):
                sources = i
                break
    if sources is None:
        sources = len(doc)
    return intro, sources


def _content_bottom(page):
    """Lowest visible content y-coordinate on a PDF page, excluding footer."""
    height = page.rect.height
    max_y = 0.0
    try:
        blocks = page.get_text("blocks")
    except Exception:
        blocks = []
    for block in blocks:
        try:
            x0, y0, x1, y1, text = block[:5]
        except Exception:
            continue
        txt = " ".join(str(text or "").split())
        if y0 > height * _FOOTER_ZONE_RATIO and len(txt) <= 4 and txt.isdigit():
            continue
        if y1 > max_y:
            max_y = float(y1)
    try:
        for drawing in page.get_drawings():
            rect = drawing.get("rect")
            if rect is None:
                continue
            # Ignore a full-page background rectangle, if any.
            if rect.width > page.rect.width * 0.98 and rect.height > height * 0.98:
                continue
            if height * 0.95 > rect.y1 > max_y:
                max_y = float(rect.y1)
    except Exception:
        pass
    return max_y


def _next_page_meaningful_lines(doc, page_idx):
    if page_idx + 1 >= len(doc):
        return []
    lines = _page_lines(doc[page_idx + 1])
    # drop a standalone page number at the top (rare) or bottom (usual)
    while lines and lines[0].isdigit() and len(lines[0]) <= 4:
        lines = lines[1:]
    while lines and lines[-1].isdigit() and len(lines[-1]) <= 4:
        lines = lines[:-1]
    return lines


def _describe_next_page(lines):
    """Return (object_label, is_subsection_start)."""
    if not lines:
        return "следующий объект", False
    first = lines[0].strip()
    sub = _SUBSECTION_RE.match(first)
    if sub:
        return f"подраздел {sub.group(1)}", True
    # Look for a caption line at the start of the next page, preferring the
    # earliest caption over an in-text mention later on the page.
    caption_patterns = [
        (r"^Продолжение\s+таблицы\s+([A-ZА-Я]\.\s*\d+|\d+(?:\.\d+)?)\b", "продолжение таблицы"),
        (r"^Таблица\s+([A-ZА-Я]\.\s*\d+|\d+(?:\.\d+)?)\b", "таблица"),
        (r"^Рисунок\s+([A-ZА-Я]\.\s*\d+|\d+(?:\.\d+)?)\b", "рисунок"),
        (r"^Листинг\s+([A-ZА-Я]\.\s*\d+|\d+(?:\.\d+)?)\b", "листинг"),
    ]
    for line in lines[:20]:
        up_line = line.strip()
        for pattern, label in caption_patterns:
            m = re.match(pattern, up_line, re.IGNORECASE)
            if m:
                num = re.sub(r"\s+", "", m.group(1))
                return f"{label} {num}", False
    return "следующий объект", False


def _is_top_level_start(lines):
    if not lines:
        return False
    return bool(_TOP_LEVEL_RE.match(lines[0].strip().upper()))


def _find_anchor_paragraph(parsed, page_number):
    """Pick the nearest document paragraph to attach the comment to."""
    if not parsed:
        return -1

    def _usable(entry):
        text = (entry.get("text") or "").strip()
        if not text:
            return False
        style = (entry.get("style_name") or "").strip().lower()
        if style.startswith("toc") or "оглавление" in style:
            return False
        return True

    on_page = [
        p for p in parsed
        if p.get("page_number") == page_number and _usable(p)
    ]
    if on_page:
        return max(on_page, key=lambda p: p.get("index", 0)).get("index", -1)
    next_page = [
        p for p in parsed
        if p.get("page_number") == page_number + 1 and _usable(p)
    ]
    if next_page:
        return min(next_page, key=lambda p: p.get("index", 0)).get("index", -1)
    before = [
        p for p in parsed
        if (p.get("page_number") or 0) <= page_number and _usable(p)
    ]
    if before:
        return max(before, key=lambda p: p.get("index", 0)).get("index", -1)
    return -1


def analyze_pdf(pdf_path, parsed_paragraphs):
    """Return a list of visual-empty-space findings for a rendered PDF."""
    try:
        try:
            import pymupdf as fitz  # PyMuPDF >= 1.24
        except Exception:
            import fitz  # older PyMuPDF
    except Exception:
        return []
    findings = []
    try:
        doc = fitz.open(pdf_path)
    except Exception:
        return []
    try:
        main_range = _find_main_range(doc)
        if not main_range:
            return []
        start_idx, end_idx = main_range
        for page_idx in range(start_idx, end_idx):
            page = doc[page_idx]
            height = page.rect.height
            if not height:
                continue
            bottom = _content_bottom(page)
            gap = height - bottom
            if gap < MIN_GAP_POINTS or gap / height < MIN_GAP_RATIO:
                continue
            next_lines = _next_page_meaningful_lines(doc, page_idx)
            if _is_top_level_start(next_lines):
                continue
            obj, is_subsection = _describe_next_page(next_lines)
            page_no = page_idx + 1
            pct = int(round(gap / height * 100))
            if is_subsection:
                message = (
                    f"Внизу страницы {page_no} остается пустое место около {pct}% страницы: "
                    f"{obj} начинается с новой страницы. Подразделы должны идти подряд; "
                    "уберите разрыв страницы и перекомпонуйте текст."
                )
            else:
                message = (
                    f"Внизу страницы {page_no} остается пустое место около {pct}% страницы: "
                    f"на следующую страницу перенесен объект ({obj}). По ГОСТ пустое "
                    "пространство в середине раздела не допускается: уменьшите рисунок "
                    "или таблицу либо перекомпонуйте текст."
                )
            anchor = _find_anchor_paragraph(parsed_paragraphs, page_no)
            excerpt = ""
            if parsed_paragraphs and 0 <= anchor < len(parsed_paragraphs):
                excerpt = (parsed_paragraphs[anchor].get("text") or "")[:120]
            findings.append({
                "page_number": page_no,
                "paragraph_index": anchor,
                "message": message,
                "excerpt": excerpt,
                "gap_percent": pct,
            })
    finally:
        doc.close()
    return findings


def find_visual_empty_spaces(docx_path=None, pdf_path=None, parsed_paragraphs=None):
    """Render (if needed) and return visual empty-space findings."""
    parsed_paragraphs = parsed_paragraphs or []
    if pdf_path and os.path.exists(pdf_path):
        return analyze_pdf(pdf_path, parsed_paragraphs)
    if not docx_path or not os.path.exists(docx_path):
        return []
    with tempfile.TemporaryDirectory(prefix="visual_gap_") as tmp:
        rendered = convert_docx_to_pdf(docx_path, tmp)
        if not rendered:
            return []
        return analyze_pdf(rendered, parsed_paragraphs)
