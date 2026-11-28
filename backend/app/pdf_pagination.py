"""
Optional accurate pagination via LibreOffice headless rendering.

BACKGROUND / WHY THIS EXISTS
-----------------------------
docx_parser.parse_paragraphs() computes an approximate page number for each
paragraph using only *explicit* page breaks and section breaks found in the
.docx XML. That heuristic completely misses natural pagination: when a page
simply fills up with text, Word starts a new page automatically without
leaving any marker in the file, so the heuristic keeps reporting "page 1" for
the entire section even if it spans five real pages.

This module fixes that by actually rendering the .docx the way a human would
see it -- via LibreOffice headless (`soffice --headless --convert-to pdf`) --
and then reading the *real* page boundaries back out of the resulting PDF
with PyMuPDF. That gives a page count and per-paragraph page number that
matches what the user would see if they opened the file and looked at the
page indicator, modulo the usual small rendering differences between
LibreOffice and MS Word (different font substitution/hinting can very
occasionally shift a line by a few points near a page boundary).

If LibreOffice isn't installed, times out, or anything else goes wrong, we
silently fall back to the original heuristic -- the app keeps working, just
less precisely, exactly as before this module existed.

MATCHING NOTES: PDF text extraction (even with PyMuPDF's `sort=True`, which
puts spans back into top-to-bottom/left-to-right reading order) can still
insert or drop whitespace around punctuation compared to the original .docx
text (an artifact of how the PDF content stream encodes justified/kerned
text). Because of that we compare paragraph text to page text with ALL
whitespace stripped out (not just collapsed) -- this is robust to those
spacing artifacts and is good enough since we only need to know *which page*
a paragraph landed on, not an exact character offset.
"""

import glob
import os
import shutil
import subprocess
import tempfile
import time


# Windows installer for LibreOffice doesn't add soffice.exe to PATH by
# default, so shutil.which("soffice") misses it even when it's installed.
# Fall back to checking the standard install locations and the LibreOffice
# bundled with the Bionic document processor.
_WINDOWS_FALLBACK_PATHS = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
]
_WINDOWS_FALLBACK_GLOBS = [
    r"C:\Program Files\Bionic\resources\app\.webpack-bionic\bin\extensions\frameworks\office-document-processor-*\LibreOffice\program\soffice.exe",
]

SOFFICE_TIMEOUT_SECONDS = 90
# Only compare this many leading characters (after stripping all whitespace)
# of a paragraph when searching for it inside the rendered page text -- long
# paragraphs can have tiny wording/formatting differences after rendering, so
# matching a reasonably sized prefix is more robust than requiring an exact
# full match.
MATCH_PREFIX_LEN = 120
# Minimum normalized (whitespace-stripped) length a paragraph's text needs
# before it's trusted to search the *whole rest of the document* for a page
# match. Short/generic/repeated snippets ("Руководитель практики",
# "(подпись)", short list captions) can match somewhere far from where the
# paragraph actually is. Since the cursor only ever moves forward and never
# back, one such false match far ahead is enough to permanently strand
# every remaining paragraph on the wrong page.
MIN_PAGE_SEARCH_LEN = 30
# Below MIN_PAGE_SEARCH_LEN, still look for the paragraph, but only within
# this many pages ahead of the cursor (not the whole rest of the document).
# This catches the common case of several short paragraphs (captions,
# blank spacer lines, form field labels) landing right at a page turn --
# without the long-range false-match risk a full-document search would
# have for such short, non-distinctive text.
SHORT_TEXT_LOOKAHEAD_PAGES = 1
# Minimum non-whitespace characters a paragraph needs before we bother
# searching for its bounding box -- very short text (list bullets, single
# characters) matches too many spurious places on a page to be useful.
MIN_BOX_SEARCH_LEN = 4


def _find_soffice_binary():
    binary = shutil.which("soffice") or shutil.which("libreoffice")
    if binary:
        return binary
    for path in _WINDOWS_FALLBACK_PATHS:
        if os.path.exists(path):
            return path
    for pattern in _WINDOWS_FALLBACK_GLOBS:
        matches = sorted(glob.glob(pattern), reverse=True)
        if matches:
            return matches[0]
    return None


def is_available() -> bool:
    return _find_soffice_binary() is not None


def _convert_to_pdf(docx_path: str, out_dir: str):
    binary = _find_soffice_binary()
    if not binary:
        return None
    try:
        subprocess.run(
            [binary, "--headless", "--convert-to", "pdf", "--outdir", out_dir, docx_path],
            check=True,
            timeout=SOFFICE_TIMEOUT_SECONDS,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception:
        return None
    base = os.path.splitext(os.path.basename(docx_path))[0]
    pdf_path = os.path.join(out_dir, base + ".pdf")
    # LibreOffice can detach and finish the conversion after the launcher
    # process returns, so poll for the result instead of checking once.
    deadline = time.time() + SOFFICE_TIMEOUT_SECONDS
    while time.time() < deadline:
        if os.path.exists(pdf_path):
            return pdf_path
        time.sleep(0.25)
    return None


def convert_docx_to_pdf(docx_path: str, out_dir: str):
    """Public wrapper used by the result-page PDF preview."""
    return _convert_to_pdf(docx_path, out_dir)


def _normalize(s: str) -> str:
    # Strip ALL whitespace (not just collapse it) -- see module docstring:
    # this is deliberately more aggressive than a plain " ".join(s.split())
    # normalization because PDF text extraction can insert/drop spaces
    # around punctuation compared to the source .docx text.
    return "".join(s.split())


def _is_toc_entry(p):
    # Word's auto-generated table of contents styles each entry "TOC 1",
    # "TOC 2", ... ("toc 1" etc. in python-docx's lowercased style name).
    # A ToC line's text is a *reference* to a heading/caption elsewhere in
    # the document, not standalone content -- searching for it can match
    # either its own line on the ToC page or the heading/caption it points
    # to, and since the cursor only ever moves forward, one such ambiguous
    # match can strand every later paragraph on the wrong page for good.
    # Skip ToC entries entirely rather than risk that.
    return (p.get("style_name") or "").strip().lower().startswith("toc")


def _assign_pages_from_pdf(parsed_paragraphs, page_texts):
    """
    Walk paragraphs in document order and locate each one's text inside the
    concatenated per-page PDF text, moving the search cursor forward
    monotonically (never backwards) so that repeated phrases in the document
    don't cause mismatches. Paragraphs whose text can't be confidently
    located (empty paragraphs, table-of-contents entries, or text that
    doesn't turn up ahead of the cursor -- e.g. it lives inside a
    table/textbox PyMuPDF orders differently) simply inherit the current
    page.
    """
    norm_pages = [_normalize(t) for t in page_texts]
    page_count = len(norm_pages) or 1

    cur_page_idx = 0
    cur_offset = 0

    updated = []
    for p in parsed_paragraphs:
        text = "" if _is_toc_entry(p) else _normalize(p.get("text", ""))

        if text:
            needle = text[:MATCH_PREFIX_LEN]
            long_enough = len(needle) >= MIN_PAGE_SEARCH_LEN
            last_page_to_try = (
                len(norm_pages) - 1
                if long_enough
                else min(cur_page_idx + SHORT_TEXT_LOOKAHEAD_PAGES, len(norm_pages) - 1)
            )
            search_page = cur_page_idx
            while search_page <= last_page_to_try:
                start_at = cur_offset if search_page == cur_page_idx else 0
                pos = norm_pages[search_page].find(needle, start_at)
                if pos != -1:
                    cur_page_idx = search_page
                    cur_offset = pos + len(needle)
                    break
                search_page += 1
            # if not found (within the whole document for long text, or
            # within SHORT_TEXT_LOOKAHEAD_PAGES for short text), keep the
            # paragraph on cur_page_idx (no move).

        page_number = cur_page_idx + 1
        updated.append({**p, "page_number": page_number})

    return updated, page_count


def _assign_paragraph_boxes(fitz_doc, paragraphs):
    """
    For each paragraph, locate its text on its already-assigned page (via
    page.search_for, which -- unlike the plain-text extraction used for page
    assignment -- understands line wrapping and returns one Rect per line the
    phrase occupies) and record its bounding boxes as fractions of the page
    size (0..1), so the frontend can position highlight overlays over a
    rendered page image of any pixel size without needing to know the PDF's
    physical page dimensions.

    Paragraphs with too-short text, or whose text search_for can't locate
    (e.g. a hyphenated line-break splits a word), simply end up with an empty
    boxes list -- they still show up in the issue list, just without a
    highlight rectangle on the page.
    """
    result = []
    for p in paragraphs:
        collapsed = " ".join(p.get("text", "").split())
        boxes = []
        if len(collapsed) >= MIN_BOX_SEARCH_LEN:
            page_idx = p["page_number"] - 1
            if 0 <= page_idx < len(fitz_doc):
                page = fitz_doc[page_idx]
                try:
                    rects = page.search_for(collapsed)
                except Exception:
                    rects = []
                pw, ph = page.rect.width, page.rect.height
                if pw and ph:
                    boxes = [
                        [r.x0 / pw, r.y0 / ph, r.x1 / pw, r.y1 / ph]
                        for r in rects
                    ]
        result.append({**p, "boxes": boxes})
    return result


# Minimum visible height (as a fraction of page height) for an interpolated
# blank-space box -- a true zero-height gap wouldn't be visible/clickable on
# screen, so pad it out to at least this much, centered on the gap.
MIN_GAP_BOX_HEIGHT = 0.012


def _fill_blank_paragraph_boxes(paragraphs):
    """
    Blank paragraphs (no text) never get a box from _assign_paragraph_boxes
    -- there's nothing to search for. That's fine for most rules (nothing
    to highlight for an empty paragraph), but the empty_space rule's whole
    point *is* to flag blank paragraphs / stray page breaks, so leaving
    them with no visible highlight defeats the purpose.

    For each blank paragraph, interpolate a highlight box spanning the
    vertical gap between the nearest preceding and following paragraph on
    the *same page* that do have a real box -- i.e. draw a band over the
    actual empty space on the page, rather than guessing. Falls back to
    the page edge when there's no neighbour on one side (blank run at the
    very top/bottom of a page), and leaves the paragraph without a box if
    neither neighbour has one (e.g. an entire page of blank paragraphs --
    nothing to anchor the interpolation to).
    """
    n = len(paragraphs)

    def _same_page_box(i, step):
        j = i + step
        while 0 <= j < n and paragraphs[j]["page_number"] == paragraphs[i]["page_number"]:
            if paragraphs[j].get("boxes"):
                return paragraphs[j]["boxes"]
            j += step
        return None

    result = list(paragraphs)
    for i, p in enumerate(result):
        if p.get("boxes") or p.get("text", "").strip():
            continue
        prev_boxes = _same_page_box(i, -1)
        next_boxes = _same_page_box(i, 1)
        if prev_boxes is None and next_boxes is None:
            continue
        y0 = max((b[3] for b in prev_boxes), default=0.0) if prev_boxes else 0.0
        y1 = min((b[1] for b in next_boxes), default=1.0) if next_boxes else 1.0
        if y1 < y0:
            y0, y1 = y1, y0
        if y1 - y0 < MIN_GAP_BOX_HEIGHT:
            mid = (y0 + y1) / 2
            y0 = max(0.0, mid - MIN_GAP_BOX_HEIGHT / 2)
            y1 = min(1.0, mid + MIN_GAP_BOX_HEIGHT / 2)
        result[i] = {**p, "boxes": [[0.08, y0, 0.92, y1]]}
    return result


def try_accurate_pagination(docx_path, parsed_paragraphs, persist_pdf_path=None):
    """
    Attempt to replace the heuristic page numbers already present in
    parsed_paragraphs with real, rendered page numbers, and (best-effort)
    attach per-paragraph highlight bounding boxes plus persist the rendered
    PDF so the frontend can display it directly.

    Returns (paragraphs, page_count, method, saved_pdf_path) where method is:
      "rendered"  -- LibreOffice + PyMuPDF succeeded, numbers are accurate
      "heuristic" -- fell back to the page/section-break approximation that
                     was already computed by docx_parser.parse_paragraphs
    saved_pdf_path is the path passed in persist_pdf_path if the PDF was
    successfully copied there, otherwise None.
    """
    fallback_count = max((p["page_number"] for p in parsed_paragraphs), default=1)

    if not parsed_paragraphs or not is_available():
        return parsed_paragraphs, fallback_count, "heuristic", None

    with tempfile.TemporaryDirectory() as tmp:
        pdf_path = _convert_to_pdf(docx_path, tmp)
        if not pdf_path:
            return parsed_paragraphs, fallback_count, "heuristic", None

        try:
            import fitz  # PyMuPDF
        except ImportError:
            return parsed_paragraphs, fallback_count, "heuristic", None

        try:
            fitz_doc = fitz.open(pdf_path)
            # sort=True reorders text spans into reading order (top-to-bottom,
            # left-to-right) -- without it, PyMuPDF can emit spans in content-
            # stream order, which for wrapped/justified paragraphs can come out
            # badly scrambled (numbers and words out of sequence).
            page_texts = [page.get_text("text", sort=True) for page in fitz_doc]
        except Exception:
            return parsed_paragraphs, fallback_count, "heuristic", None

        try:
            updated, page_count = _assign_pages_from_pdf(parsed_paragraphs, page_texts)
            updated = _assign_paragraph_boxes(fitz_doc, updated)
            updated = _fill_blank_paragraph_boxes(updated)
        except Exception:
            fitz_doc.close()
            return parsed_paragraphs, fallback_count, "heuristic", None

        fitz_doc.close()

        saved_pdf_path = None
        if persist_pdf_path:
            try:
                shutil.copy(pdf_path, persist_pdf_path)
                saved_pdf_path = persist_pdf_path
            except Exception:
                saved_pdf_path = None

        return updated, page_count, "rendered", saved_pdf_path
