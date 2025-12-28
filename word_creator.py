from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def create_word_doc():
    doc = Document()

    # ---- TITLE ----
    p = doc.add_paragraph("FORM ‘A’")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True
    p.runs[0].font.size = Pt(14)

    p = doc.add_paragraph("MEDIATION APPLICATION FORM")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.runs[0].bold = True

    p = doc.add_paragraph("[REFER RULE 3(1)]")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p = doc.add_paragraph("Mumbai District Legal Services Authority City Civil Court, Mumbai")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    
    doc.add_paragraph("\n")

    # ---- DETAILS OF PARTIES ----
    h = doc.add_paragraph("DETAILS OF PARTIES:")
    h.runs[0].bold = True

    table = doc.add_table(rows=6, cols=2)
    table.style = "Table Grid"

    table.cell(0, 0).text = "Name of Applicant"
    table.cell(0, 1).text = "{{client_name}}"

    table.cell(1, 0).text = "Registered Address"
    table.cell(1, 1).text = "{{branch_address}}"

    table.cell(2, 0).text = "Correspondence Address"
    table.cell(2, 1).text = "{{branch_address}}"

    table.cell(3, 0).text = "Telephone No."
    table.cell(3, 1).text = "{{telephone}}"

    table.cell(4, 0).text = "Mobile No."
    table.cell(4, 1).text = "{{mobile}}"

    table.cell(5, 0).text = "Email ID"
    table.cell(5, 1).text = "info@kslegal.co.in"

    doc.add_paragraph("\n")

    # ---- OPPOSITE PARTY DETAILS ----
    h = doc.add_paragraph("Name, Address and Contact details of Opposite Party:")
    h.runs[0].bold = True

    table2 = doc.add_table(rows=6, cols=2)
    table2.style = "Table Grid"

    table2.cell(0, 0).text = "Name"
    table2.cell(0, 1).text = "{{customer_name}}"

    table2.cell(1, 0).text = "Registered Address"
    table2.cell(1, 1).text = "{{address1}}"

    table2.cell(2, 0).text = "Correspondence Address"
    table2.cell(2, 1).text = "{{address1}}"

    table2.cell(3, 0).text = "Telephone No."
    table2.cell(3, 1).text = ""

    table2.cell(4, 0).text = "Mobile No."
    table2.cell(4, 1).text = ""

    table2.cell(5, 0).text = "Email ID"
    table2.cell(5, 1).text = ""

    doc.add_paragraph("\n")

    # ---- DETAILS OF DISPUTE ----
    h = doc.add_paragraph("DETAILS OF DISPUTE:")
    h.runs[0].bold = True

    doc.add_paragraph(
        "THE COMMERCIAL COURTS (PRE-INSTITUTION MEDIATION AND SETTLEMENT) RULES, 2018"
    )

    doc.add_paragraph(
        "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):"
    )

    doc.add_paragraph("\n\n")

    doc.save("output_generated.docx")
