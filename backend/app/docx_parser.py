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
    s = style_name.strip().lower()
    return s.startswith("heading") or s.startswith("заголовок")


def build_section_start_paragraph_ids(document):
    """
    Map each body paragraph element to whether it is the very first paragraph
    of a new section (sections after the first start a new page).
    Returns a set of paragraph element ids (python id() of the lxml element)
    that are the first paragraph following a sectPr break.
    """
    # Body-level sectPr (not the one inside the last paragraph) marks a section
    # break placed on the paragraph that *contains* it. In python-docx, a
    # section break is represented as a sectPr inside the pPr of the LAST
    # paragraph of the section that is ending (except the very final section,
    # whose sectPr lives at the body level, at the end).
    # So: the paragraph *after* one containing an inline sectPr starts a new page.
    body = document.element.body
    para_elements = body.findall(qn("w:p"))
    new_section_start_ids = set()
    trigger_next = False
    for p in para_elements:
        if trigger_next:
            new_section_start_ids.add(id(p))
            trigger_next = False
        ppr = p.find(qn("w:pPr"))
        if ppr is not None and ppr.find(qn("w:sectPr")) is not None:
            trigger_next = True
    return new_section_start_ids


def parse_paragraphs(document):
    """
    Returns a list of dicts:
      {index, text, page_number, is_heading, style_name, alignment, has_page_break_before}
    """
    section_start_ids = build_section_start_paragraph_ids(document)
    result = []
    page = 1
    for idx, paragraph in enumerate(document.paragraphs):
        p_elem = paragraph._p
        starts_new_section = id(p_elem) in section_start_ids
        has_break = _paragraph_has_page_break(paragraph)

        if starts_new_section and idx != 0:
            page += 1

        style_name = _style_name(paragraph)
        text = paragraph.text

        entry = {
            "index": idx,
            "text": text,
            "page_number": page,
            "is_heading": is_heading_style(style_name),
            "style_name": style_name,
            "alignment": int(paragraph.alignment) if paragraph.alignment is not None else None,
            "has_page_break_before": has_break,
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
