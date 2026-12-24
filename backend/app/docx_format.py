"""Effective (style-aware) paragraph formatting resolution.

`python-docx` exposes only the *direct* formatting of a paragraph/run. Real
documents (and the university templates) routinely put alignment, first-line
indent, all-caps and "page break before" on a named paragraph style instead.
Reading only the direct value makes a correctly formatted heading look
unformatted, so these helpers walk the style chain:

    paragraph direct value -> paragraph style -> base styles -> None
"""

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Emu


def _doc_default_pPr(paragraph):
    """Paragraph defaults from styles.xml (Google Docs puts real formatting here)."""
    try:
        defaults = paragraph.part.document.styles.element.find(qn("w:docDefaults"))
        ppr_default = defaults.find(qn("w:pPrDefault")) if defaults is not None else None
        return ppr_default.find(qn("w:pPr")) if ppr_default is not None else None
    except Exception:
        return None


def iter_style_chain(style):
    """Yield `style` and its base styles, guarding against cycles."""
    seen = set()
    while style is not None and id(style) not in seen:
        seen.add(id(style))
        yield style
        try:
            style = style.base_style
        except Exception:
            style = None


def _paragraph_format(style):
    try:
        return style.paragraph_format
    except Exception:
        return None


def _direct_paragraph_format(paragraph, attr):
    try:
        return getattr(paragraph.paragraph_format, attr)
    except Exception:
        return None


def _style_paragraph_format(paragraph, attr):
    try:
        chain = iter_style_chain(paragraph.style)
    except Exception:
        return None
    for style in chain:
        pf = _paragraph_format(style)
        if pf is None:
            continue
        try:
            value = getattr(pf, attr)
        except Exception:
            continue
        if value is not None:
            return value
    return None


def effective_alignment(paragraph):
    """Paragraph alignment including style inheritance (None = default/left)."""
    direct = _direct_paragraph_format(paragraph, "alignment")
    if direct is not None:
        return direct
    styled = _style_paragraph_format(paragraph, "alignment")
    if styled is not None:
        return styled
    ppr = _doc_default_pPr(paragraph)
    jc = ppr.find(qn("w:jc")) if ppr is not None else None
    value = jc.get(qn("w:val")) if jc is not None else None
    return {
        "both": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }.get(value)


def effective_first_line_indent(paragraph):
    """First-line indent including style inheritance (None = no indent)."""
    # A leading tab is a common manual way to make a red line in Word.
    try:
        if paragraph.text.startswith("\t"):
            return Emu(450000)  # 1.25 cm
    except Exception:
        pass
    direct = _direct_paragraph_format(paragraph, "first_line_indent")
    if direct is not None:
        return direct
    # Google Docs writes fractional twips (e.g. firstLine="708.6"), which
    # python-docx cannot parse. Read the raw value and convert it ourselves.
    try:
        pPr = paragraph._p.pPr
        ind = pPr.find(qn("w:ind")) if pPr is not None else None
        raw = ind.get(qn("w:firstLine")) if ind is not None else None
        if not raw and ind is not None:
            raw = ind.get(qn("w:left"))
        if raw:
            return Emu(int(float(raw) * 635))
    except (TypeError, ValueError, AttributeError):
        pass
    try:
        for style in iter_style_chain(paragraph.style):
            style_pPr = style.element.pPr
            style_ind = style_pPr.find(qn("w:ind")) if style_pPr is not None else None
            raw = style_ind.get(qn("w:firstLine")) if style_ind is not None else None
            if not raw and style_ind is not None:
                raw = style_ind.get(qn("w:left"))
            if raw:
                return Emu(int(float(raw) * 635))
    except (TypeError, ValueError, AttributeError):
        pass
    styled = _style_paragraph_format(paragraph, "first_line_indent")
    if styled is not None:
        return styled
    ppr = _doc_default_pPr(paragraph)
    ind = ppr.find(qn("w:ind")) if ppr is not None else None
    raw = ind.get(qn("w:firstLine")) if ind is not None else None
    if not raw and ind is not None:
        raw = ind.get(qn("w:left"))
    if raw:
        try:
            return Emu(int(float(raw) * 635))
        except (TypeError, ValueError):
            pass
    return None


def effective_page_break_before(paragraph):
    """True if the paragraph starts a new page via direct or style setting."""
    direct = _direct_paragraph_format(paragraph, "page_break_before")
    if direct is not None:
        return bool(direct)
    value = _style_paragraph_format(paragraph, "page_break_before")
    return bool(value)


def effective_all_caps(paragraph):
    """True if the paragraph is displayed in capitals via run or style."""
    for run in paragraph.runs:
        if not run.text.strip():
            continue
        try:
            if run.font.all_caps:
                return True
        except Exception:
            continue
    try:
        chain = iter_style_chain(paragraph.style)
    except Exception:
        return False
    for style in chain:
        try:
            font = style.font
        except Exception:
            continue
        if font is not None and font.all_caps:
            return True
    return False


def effective_bold(run, paragraph):
    """True if the run is bold via direct formatting, run style or paragraph style."""
    try:
        if run.bold is not None:
            return bool(run.bold)
    except Exception:
        pass
    try:
        run_style = run.style
    except Exception:
        run_style = None
    if run_style is not None:
        for style in iter_style_chain(run_style):
            try:
                font = style.font
            except Exception:
                continue
            if font is not None and font.bold is not None:
                return bool(font.bold)
    try:
        chain = iter_style_chain(paragraph.style)
    except Exception:
        return False
    for style in chain:
        try:
            font = style.font
        except Exception:
            continue
        if font is not None and font.bold is not None:
            return bool(font.bold)
    return False
