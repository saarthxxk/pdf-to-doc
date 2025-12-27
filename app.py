from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT

#Doc Setup
doc = Document()

section = doc.sections[0]
section.top_margin = Inches(0.6)

def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.left_indent = Inches(0.15)
    p.paragraph_format.right_indent = Inches(0.15)

    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(11)

#title
title = doc.add_paragraph()
title.paragraph_format.space_before = Pt(0)
title.paragraph_format.space_after = Pt(4)

run = title.add_run(
    "FORM ‘A’\n"
    "MEDIATION APPLICATION FORM\n"
    "[REFER RULE 3(1)]"
)
run.bold = True
run.font.size = Pt(13)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

p1 = doc.add_paragraph("Mumbai District Legal Services Authority")
p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
p1.paragraph_format.space_after = Pt(2)

p2 = doc.add_paragraph("City Civil Court, Mumbai")
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER

#Application table
table = doc.add_table(rows=7, cols=3)
table.style = "Table Grid"
table.autofit = False

table.columns[0].width = Inches(0.4)
table.columns[1].width = Inches(2.0)
table.columns[2].width = Inches(4.2)

# Row 0
header = table.rows[0].cells
merged_header = header[0].merge(header[2])
set_cell_text(merged_header, "DETAILS OF PARTIES:", bold=True)
# Row 1
set_cell_text(table.cell(1, 0), "1")
set_cell_text(table.cell(1, 1), "Name of Applicant", bold=True)
set_cell_text(table.cell(1, 2), "{{client_name}}")
# Row 2
set_cell_text(table.cell(2, 0), "")
merged = table.cell(2, 1).merge(table.cell(2, 2))
set_cell_text(merged, "Address and contact details of Applicant", bold=True)
# Row 3
addr_sno = table.cell(3, 0)
set_cell_text(addr_sno, "1")
addr_sno.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

addr_label = table.cell(3, 1)
set_cell_text(addr_label, "Address", bold=True)
addr_label.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

addr_val = table.cell(3, 2)
addr_val.text = ""
p = addr_val.paragraphs[0]
p.add_run("REGISTERED ADDRESS:\n").bold = True
p.add_run("{{branch_address}}\n\n")
p.add_run("CORRESPONDENCE BRANCH ADDRESS:\n").bold = True
p.add_run("{{branch_address}}")

# Row 4
set_cell_text(table.cell(4, 1), "Telephone No.", bold=True)
set_cell_text(table.cell(4, 2), "{{mobile}}")

# Row 5
set_cell_text(table.cell(5, 1), "Mobile No.", bold=True)

# Row 6
set_cell_text(table.cell(6, 1), "Email ID", bold=True)
set_cell_text(table.cell(6, 2), "info@kslegal.co.in")
#opp table
opp = doc.add_table(rows=5, cols=3)
opp.style = "Table Grid"
opp.autofit = False

opp.columns[0].width = Inches(0.4)
opp.columns[1].width = Inches(2.0)
opp.columns[2].width = Inches(4.2)

# Row 0
set_cell_text(opp.cell(0, 0), "2")
set_cell_text(opp.cell(0, 1), "Name of Opposite Party", bold=True)
set_cell_text(opp.cell(0, 2), "{{customer_name}}")

# Row1 
set_cell_text(opp.cell(1, 0), "")
merged2 = opp.cell(1, 1).merge(opp.cell(1, 2))
set_cell_text(merged2, "Address and contact details of Defendant/s", bold=True)

# Row 2
set_cell_text(opp.cell(2, 1), "Address", bold=True)
set_cell_text(
    opp.cell(2, 2),
    "{% if address1 and address1 != \"\" %}{{address1}}{% else %} ________________ {% endif %}"
)

# Row 3
set_cell_text(opp.cell(3, 1), "Telephone No.", bold=True)

# Row 4
set_cell_text(opp.cell(4, 1), "Mobile No.", bold=True)
#dispute table
dispute = doc.add_table(rows=3, cols=3)
dispute.style = "Table Grid"
dispute.autofit = False

dispute.columns[0].width = Inches(0.4)
dispute.columns[1].width = Inches(2.0)
dispute.columns[2].width = Inches(4.2)

# Row 0
row = dispute.rows[0].cells
row[0].merge(row[2])
set_cell_text(row[0], "DETAILS OF DISPUTE:", bold=True)

# Row 1
row = dispute.rows[1].cells
row[0].merge(row[2])
set_cell_text(
    row[0],
    "THE COMM. COURTS (PRE-INSTITUTION………SETTLEMENT) RULES, 2018",
    bold=True
)

# Row 2
row = dispute.rows[2].cells
set_cell_text(row[0], "")
merged = row[1].merge(row[2])
set_cell_text(
    merged,
    "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):"
)
#created
doc.save("output.docx")
print("Document created successfully")
