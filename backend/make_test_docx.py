"""Creates a test .docx that deliberately violates several GOST rules,
and includes one correctly-formatted paragraph, for smoke testing."""

from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH


def build(path):
    doc = Document()

    section = doc.sections[0]
    # Deliberately WRONG margins
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)

    # Bad heading: "Введение" not centered, not bold, not uppercase
    p1 = doc.add_paragraph("Введение")
    p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p1.runs[0]
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.bold = False

    # Bad body paragraph: Arial 11pt, not justified, no indent
    p2 = doc.add_paragraph(
        "Это тестовый абзац с неправильным форматированием шрифта и выравнивания для проверки системы."
    )
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for r in p2.runs:
        r.font.name = "Arial"
        r.font.size = Pt(11)
    p2.paragraph_format.first_line_indent = Cm(0)
    p2.paragraph_format.line_spacing = 1.0
    p2.paragraph_format.space_before = Pt(6)
    p2.paragraph_format.space_after = Pt(6)

    # Bullet list using "*"
    p3 = doc.add_paragraph("* первый пункт списка с маркером звёздочка")
    for r in p3.runs:
        r.font.name = "Arial"
        r.font.size = Pt(11)

    # Numbered list wrong style "1. пункт"
    p4 = doc.add_paragraph("1. пункт нумерованного списка старого образца")
    for r in p4.runs:
        r.font.name = "Arial"
        r.font.size = Pt(11)

    # A GOOD, correctly formatted paragraph per GOST (to confirm no over-flagging)
    p5 = doc.add_paragraph(
        "Настоящий абзац оформлен полностью в соответствии с требованиями ГОСТ Р 7.32-2017 и не должен вызывать замечаний системы проверки форматирования документов."
    )
    p5.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p5.paragraph_format.first_line_indent = Cm(1.25)
    p5.paragraph_format.line_spacing = 1.5
    p5.paragraph_format.space_before = Pt(0)
    p5.paragraph_format.space_after = Pt(0)
    for r in p5.runs:
        r.font.name = "Times New Roman"
        r.font.size = Pt(14)

    # Add a page break then a second page paragraph, to test page-exclusion.
    p6 = doc.add_paragraph()
    run6 = p6.add_run()
    run6.add_break(  # page break
        __import__("docx.enum.text", fromlist=["WD_BREAK"]).WD_BREAK.PAGE
    )

    p7 = doc.add_paragraph("Абзац на второй странице с неправильным шрифтом Arial размером 11 пунктов текста.")
    p7.alignment = WD_ALIGN_PARAGRAPH.LEFT
    for r in p7.runs:
        r.font.name = "Arial"
        r.font.size = Pt(11)

    doc.save(path)
    print(f"Saved test docx to {path}")


if __name__ == "__main__":
    import sys
    build(sys.argv[1] if len(sys.argv) > 1 else "test_doc.docx")
