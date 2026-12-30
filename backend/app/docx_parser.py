"""
Parsing helpers for .docx documents.

IMPORTANT LIMITATION: python-docx has no layout engine, so it cannot compute
true rendered page numbers (those depend on font metrics, page size, MS Word's
line-breaking algorithm, etc). We approximate "pages" by scanning paragraphs in
document order and incrementing a page counter whenever we see:
  (a) an explicit page-break run (<w:br w:type="page"/>), or
  (b) the start of a new document section (each section after the first
      begins on a new page in python-docx's `document.sections`).
Every paragraph is tagged with the page counter value active when it was
encountered (starting at 1). This is used both for `page_number` on issues
and for the "exclude pages" feature. It is an approximation, not a true
visual page number -- see README for details.
"""

from docx.oxml.ns import qn

from .docx_format import effective_page_break_before


WD_PAGE_BREAK = "page"


def _paragraph_has_page_break(paragraph):
    """Return True if any run in the paragraph contains an explicit page break."""
    for run in paragraph.runs:
        for br in run._r.findall(qn("w:br")):
            if br.get(qn("w:type")) == WD_PAGE_BREAK:
                return True
    return False


def _style_name(paragraph):
    try:
        return paragraph.style.name if paragraph.style is not None else ""
    except Exception:
        return ""


def is_heading_style(style_name: str) -> bool:
    if not style_name:
        return False
    s = style_name.strip().lower().lstrip("+").strip()
    return s.startswith("heading") or s.startswith("заголовок") or "заголовок" in s


def build_section_start_paragraph_ids(document):
    """
    Return the set of XPath paths of the body paragraphs that are the very
    first paragraph of a new section (sections after the first start a new
    page). Paths are used instead of object ids: lxml creates temporary
    proxies for the same XML node, and a bare id() can be reused after the
    proxy is garbage-collected.
    """
    # Body-level sectPr (not the one inside the last paragraph) marks a section
    # break placed on the paragraph that *contains* it. In python-docx, a
    # section break is represented as a sectPr inside the pPr of the LAST
    # paragraph of the section that is ending (except the very final section,
    # whose sectPr lives at the body level, at the end).
    # So: the paragraph *after* one containing an inline sectPr starts a new page.
    body = document.element.body
    para_elements = body.findall(qn("w:p"))
    new_section_start_paths = set()
    trigger_next = False
    for p in para_elements:
        if trigger_next:
            new_section_start_paths.add(p.getroottree().getpath(p))
            trigger_next = False
        ppr = p.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
            trigger_next = True
    return new_section_start_paths


def _paragraph_text(paragraph):
    """Plain text including Word field results (SEQ, TOC, ref, ...).

    python-docx's Paragraph.text skips w:fldSimple results, so captions like
    "Рисунок {SEQ Рисунок} – Название" look like "Рисунок  – Название".
    """
    parts = []
    for node in paragraph._p.iter():
        if node.tag == qn("w:t"):
            parts.append(node.text or "")
        elif node.tag == qn("w:tab"):
            parts.append("\t")
        elif node.tag == qn("w:br"):
            parts.append("\n")
    return "".join(parts)


def parse_paragraphs(document):
    """
    Returns a list of dicts:
      {index, text, page_number, is_heading, style_name, alignment,
       has_page_break_before, page_break_before, starts_new_page}
    """
    section_start_paths = build_section_start_paragraph_ids(document)
    result = []
    page = 1
    for idx, paragraph in enumerate(document.paragraphs):
        p_elem = paragraph._p
        starts_new_section = p_elem.getroottree().getpath(p_elem) in section_start_paths
        page_break_before = effective_page_break_before(paragraph)
        has_break = _paragraph_has_page_break(paragraph)

        if idx != 0 and (starts_new_section or page_break_before):
            page += 1

        style_name = _style_name(paragraph)
        text = _paragraph_text(paragraph)

        entry = {
            "index": idx,
            "text": text,
            "page_number": page,
            "is_heading": is_heading_style(style_name),
            "style_name": style_name,
            "alignment": int(paragraph.alignment) if paragraph.alignment is not None else None,
            "has_page_break_before": has_break,
            "page_break_before": page_break_before,
            "starts_new_page": bool(starts_new_section or page_break_before or has_break),
        }
        result.append(entry)

        # If this paragraph itself contains an explicit page break, the NEXT
        # paragraph starts on a new page.
        if has_break:
            page += 1

    return result


def compute_page_count(parsed_paragraphs):
    if not parsed_paragraphs:
        return 1
    return max(p["page_number"] for p in parsed_paragraphs)
