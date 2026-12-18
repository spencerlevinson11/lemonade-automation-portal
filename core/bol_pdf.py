"""Print both sections of the filled BOL workbook on individual Letter pages."""
from io import BytesIO
from reportlab.lib.pagesizes import letter
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen.canvas import Canvas


def render_bol(sheet):
    output = BytesIO()
    pdf = Canvas(output, pagesize=letter)
    pdf.setTitle("Straight Bill of Lading")
    ink, muted, rule = "#142B3C", "#395A68", "#90A7B0"

    def text(x, top, width, height, value, size=10, bold=False, color=ink):
        if value is None:
            return
        font = "Helvetica-Bold" if bold else "Helvetica"
        content = str(value).strip()
        while size > 3:
            lines = simpleSplit(content, font, size, width)
            if len(lines) * size * 1.12 <= height and all(
                    pdf.stringWidth(line, font, size) <= width for line in lines):
                break
            size -= 0.25
        pdf.setFillColor(color)
        pdf.setFont(font, size)
        for i, line in enumerate(lines):
            pdf.drawString(x, 792 - top - size - i * size * 1.12, line)

    def box(x, top, width, height, label, value=None):
        pdf.setStrokeColor(rule)
        pdf.setLineWidth(0.55)
        pdf.rect(x, 792-top-height, width, height)
        text(x+6, top+4, width-12, 10, label, 7.5, True, muted)
        text(x+6, top+16, width-12, height-19, value, 10, True)

    for offset in (0, 39):
        def cell(ref):
            return sheet[f"{ref[0]}{int(ref[1:])+offset}"].value

        text(30, 22, 550, 13, cell("A1"), 9, True, muted)
        text(30, 37, 552, 23, cell("A2"), 17, True)
        ship_date = cell("H4")
        box(30, 67, 218, 37, "CARRIER", cell("B3"))
        box(248, 67, 112, 37, "SHIPPER’S #", cell("H2"))
        box(360, 67, 112, 37, "CARRIER’S", cell("H3"))
        box(472, 67, 110, 37, "DATE", ship_date.strftime("%m/%d/%Y") if ship_date else "")
        for i, (label, ref) in enumerate((("QUOTE #","B9"), ("PRO #","B10"),
                                           ("PO #","G10"), ("SEAL #","G11"))):
            box(30+i*138, 104, 138, 36, label, cell(ref))
        text(30, 145, 552, 78, cell("A4"), 7.4)
        for x, title, refs in ((30, "A12", ("C12","C13","C14","C15")),
                               (306, "D12", ("E13","E14","E15","E16"))):
            box(x, 229, 276, 93, cell(title))
            for i, ref in enumerate(refs):
                text(x+6, 247+i*17, 264, 16, cell(ref), 11, i == 0)
        x = 30
        for col, width in zip("ABCDEF", (65, 39, 215, 70, 48, 115)):
            box(x, 330, width, 104, cell(col+"17"))
            for i in range(4):
                text(x+6, 349+i*20, width-12, 19, cell(col+str(18+i)), 10, i == 0)
            x += width
        text(30, 440, 552, 15, cell("C24"), 10, True)
        box(30, 462, 285, 52, cell("A25"))
        text(36, 488, 265, 12, cell("A26"), 8, True)
        box(315, 462, 104, 52, "C.O.D. AMOUNT")
        box(419, 462, 163, 52, "C.O.D. FEE")
        text(425, 479, 151, 30, "PREPAID     YES / NO\nCOLLECT    YES / NO", 9)
        text(30, 522, 552, 66, cell("A27"), 8)
        text(30, 591, 552, 38, cell("A31"), 9, True)
        box(30, 637, 215, 46, cell("A32"), cell("A33"))
        box(245, 637, 185, 46, cell("D32"))
        box(430, 637, 152, 46, cell("G32"), cell("H32"))
        for x, ref in ((30, "A34"), (314, "D34")):
            pdf.line(x, 56, x+268, 56)
            text(x, 740, 268, 14, cell(ref), 8, True, muted)
        pdf.showPage()
    pdf.save()
    return output.getvalue()
