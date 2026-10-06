import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

def set_cell_background(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill_hex)
    tcPr.append(shd)

def create_report():
    doc = docx.Document()

    # Set page margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.8)
        section.right_margin = Inches(0.8)

    # 1. TITLE PAGE
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = p.add_run("A. M. Patel Institute of Computer Studies\nGanpat University, Kherva\n\n")
    run.font.name = 'Arial'
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(11, 37, 69)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = p_title.add_run("A Project Report On\n\n")
    r1.font.size = Pt(14)
    r1.font.bold = True
    r2 = p_title.add_run("“KitchenKoach”\n")
    r2.font.size = Pt(22)
    r2.font.bold = True
    r2.font.color.rgb = RGBColor(11, 37, 69)
    r3 = p_title.add_run("Online Recipe Sharing & Grocery Management System\n\n\n")
    r3.font.size = Pt(13)
    r3.font.italic = True

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_sub = p_sub.add_run("Submitted By\n")
    r_sub.font.bold = True
    r_sub.font.underline = True
    p_sub.add_run("Student Name\nEnrollment No: _______________\nGroup No :- 01\n\n")
    p_sub.add_run("B.C.A Sem – V\nYear : 2024 – 2025\n\n")
    
    r_guide = p_sub.add_run("Internal Guide\n")
    r_guide.font.bold = True
    r_guide.font.underline = True
    p_sub.add_run("Dr. Savan K Patel\n\n")

    r_to = p_sub.add_run("Submitted To\n")
    r_to.font.bold = True
    r_to.font.underline = True
    p_sub.add_run("Acharya Motibhai Patel Institute Of Computer Studies\nGanpat University\nKherva-382711\n")

    doc.add_page_break()

    # 2. CERTIFICATE
    h_cert = doc.add_paragraph()
    h_cert.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_cert = h_cert.add_run("CERTIFICATE\n\n")
    r_cert.font.size = Pt(18)
    r_cert.font.bold = True
    r_cert.font.underline = True
    r_cert.font.color.rgb = RGBColor(11, 37, 69)

    p_towhom = doc.add_paragraph()
    p_towhom.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_towhom = p_towhom.add_run("TO WHOM SO EVER IT MAY CONCERN\n\n")
    r_towhom.font.bold = True

    p_cert_body = doc.add_paragraph()
    p_cert_body.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cert_body.add_run(
        "This is to certify that the student of B.C.A. Semester – V has completed the project work titled "
        "“KITCHENKOACH (ONLINE RECIPE SHARING & GROCERY MANAGEMENT SYSTEM)” by satisfactorily fulfilling the requirement "
        "for subject U35A5SDPI in the year 2024 – 25.\n\n"
    )

    t_cert = doc.add_table(rows=2, cols=3)
    t_cert.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["No.", "Name", "Enrollment No."]
    for i, h in enumerate(headers):
        t_cert.rows[0].cells[i].text = h
        set_cell_background(t_cert.rows[0].cells[i], "0B2545")
        for p in t_cert.rows[0].cells[i].paragraphs:
            for r in p.runs:
                r.font.bold = True
                r.font.color.rgb = RGBColor(255, 255, 255)
    t_cert.rows[1].cells[0].text = "1."
    t_cert.rows[1].cells[1].text = "____________________"
    t_cert.rows[1].cells[2].text = "____________________"

    doc.add_paragraph("\n\n\n\n")
    p_sig = doc.add_paragraph()
    p_sig.add_run("Internal Guide\t\t\tProgram Co-Ordinator\t\t\tDEAN, FCA\n")
    p_sig.add_run("Dr. Savan K Patel\t\t\tDr. Savan K Patel\t\t\tDr. Nirbhay Chaubey\n")

    doc.add_page_break()

    # 3. ACKNOWLEDGEMENT
    h_ack = doc.add_paragraph()
    h_ack.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_ack = h_ack.add_run("ACKNOWLEDGEMENT\n\n")
    r_ack.font.size = Pt(18)
    r_ack.font.bold = True
    r_ack.font.underline = True
    r_ack.font.color.rgb = RGBColor(11, 37, 69)

    doc.add_paragraph(
        "An acknowledgement should be an expression of genuine gratitude and not a set of platitudes. "
        "Here we pen down the thankfulness. We owe to all those who made this endeavor ours successful. "
        "We do not want to miss the opportunity to thank all those who have helped us either directly or indirectly, "
        "through their constant guidance, which helped us put in our best.\n\n"
        "We are deeply thankful to Dr. Savan K. Patel for helping in our project as a project coordinator and project guide.\n\n"
        "We are thankful to AMPICS for providing us an opportunity to work on their premises, guidance & cooperation during the project.\n\n"
        "All other staff members of AMPICS institute of Computer Studies, Kherva, who supported and guided us greatly during the tenure "
        "of the project, sincere thanks to all of them.\n"
    )

    doc.add_page_break()

    # 4. PREFACE
    h_pref = doc.add_paragraph()
    h_pref.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_pref = h_pref.add_run("PREFACE\n\n")
    r_pref.font.size = Pt(18)
    r_pref.font.bold = True
    r_pref.font.underline = True
    r_pref.font.color.rgb = RGBColor(11, 37, 69)

    doc.add_paragraph(
        "Welcome to the project report developed for KitchenKoach undertaken at AMPICS located at Ganpat University, Kherva.\n\n"
        "The project report has been made to ease the understanding of the website developed for full time project fulfillment in BCA SEM-V. "
        "The documentation includes intro-page, college certificate, index, project profile, existing system, need for new system, "
        "minimum requirements, system flow-chart, DFD up to first level, entity relationship diagram, data dictionary (12 tables), "
        "process descriptions, process algorithms, UI/UX screens, testing, post-implementation review, future enhancements, and bibliography.\n"
    )

    doc.add_page_break()

    # 5. INDEX
    h_idx = doc.add_paragraph()
    h_idx.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_idx = h_idx.add_run("INDEX\n\n")
    r_idx.font.size = Pt(18)
    r_idx.font.bold = True
    r_idx.font.underline = True
    r_idx.font.color.rgb = RGBColor(11, 37, 69)

    index_items = [
        ("1", "About Organization", "06"),
        ("2", "Project Profile", "07"),
        ("3", "Existing System", "08"),
        ("4", "Need for New system", "09"),
        ("5", "Hardware Requirement", "10"),
        ("6", "Software Requirement", "11"),
        ("7", "System Flow Chart (Admin & User)", "12 - 19"),
        ("8", "Data Flow Diagram (DFD)", "20 - 24"),
        ("9", "ER Diagram", "25 - 26"),
        ("10", "Data Dictionary", "27 – 33"),
        ("11", "Process Description (Admin & User)", "34 – 37"),
        ("12", "Process Algorithm (Admin & User)", "38 – 40"),
        ("13", "Input / Output Design (Admin & User)", "41 – 63"),
        ("14", "Testing", "64"),
        ("15", "Post Implementation Review", "65"),
        ("16", "Future Enhancement", "66"),
        ("17", "Bibliography", "67")
    ]

    t_idx = doc.add_table(rows=len(index_items)+1, cols=3)
    t_idx.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_idx.rows[0].cells[0].text = "Sl. No."
    t_idx.rows[0].cells[1].text = "TITLE"
    t_idx.rows[0].cells[2].text = "PAGE No."
    for c in t_idx.rows[0].cells:
        set_cell_background(c, "0B2545")
        for p in c.paragraphs:
            for r in p.runs:
                r.font.bold = True
                r.font.color.rgb = RGBColor(255, 255, 255)

    for i, item in enumerate(index_items):
        row = t_idx.rows[i+1]
        row.cells[0].text = item[0]
        row.cells[1].text = item[1]
        row.cells[2].text = item[2]

    doc.add_page_break()

    # Save document
    doc.save("KitchenKoach_Project_Report.docx")
    print("Report saved successfully as KitchenKoach_Project_Report.docx")

if __name__ == "__main__":
    create_report()
