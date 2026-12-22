"""Rebuild invoice.docx, a small template with its tags typed as plain text. Needs python-docx."""
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH

MONEY = "type='NUMBER' format='category:currency;format:$#,##0.00;'"
d = docx.Document()
d.add_heading("Invoice <wr:out select='/invoice/@number'/>", 0)
d.add_paragraph("Date: <wr:out select='/invoice/date' type='DATE' format='category:date;format:MMMM d, yyyy;'/>")
d.add_paragraph("Bill to: <wr:out select='/invoice/customer/name'/>, <wr:out select='/invoice/customer/city'/>")
table = d.add_table(3, 4, style="Light Grid Accent 1")
rows = [["Item", "Quantity", "Price", "Amount"],
        ["<wr:forEach select='/invoice/line' var='line'><wr:out select='${line.item}'/>",
         "<wr:out select='${line.quantity}' type='NUMBER' var='q'/>",
         f"<wr:out select='${{line.price}}' {MONEY} var='p'/>",
         f"<wr:out select='=PRODUCT(${{q}},${{p}})' {MONEY} var='amount'/>"
         "<wr:set select='=${total}+${amount}' var='total'/>"],
        ["</wr:forEach>Total", "", "", f"<wr:out select='${{total}}' {MONEY}/>"]]
d.paragraphs[0].insert_paragraph_before("<wr:set select='0' var='total'/>")
for r, row in enumerate(rows):
    for c, text in enumerate(row):
        p = table.cell(r, c).paragraphs[0]
        p.text = text
        if c:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
d.add_paragraph()
d.add_paragraph("<wr:if select='=${total} > ${discountOver}'>This order qualifies for a discount on your next purchase."
                "<wr:else/>Thank you for your order.</wr:if>")
d.save(Path(__file__).with_name("invoice.docx"))
