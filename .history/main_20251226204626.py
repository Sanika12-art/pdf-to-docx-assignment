from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Create Word document
doc = Document()

# -------------------- TITLE --------------------
title = doc.add_heading("MEDIATION APPLICATION FORM", level=1)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

# -------------------- SUBTITLE --------------------
sub = doc.add_paragraph("FORM ‘A’\n[REFER RULE 3(1)]")
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

# -------------------- COURT DETAILS --------------------
court = doc.add_paragraph(
    "Mumbai District Legal Services Authority\n"
    "City Civil Court, Mumbai"
)
court.alignment = WD_ALIGN_PARAGRAPH.CENTER

# -------------------- SECTION: DETAILS OF PARTIES --------------------
section = doc.add_paragraph("\nDETAILS OF PARTIES:\n")
section.runs[0].bold = True

# -------------------- APPLICANT DETAILS --------------------
applicant_title = doc.add_paragraph("1  Name of Applicant\n")
applicant_title.runs[0].bold = True

doc.add_paragraph("{{client_name}}\n")

applicant_addr_title = doc.add_paragraph(
    "Address and contact details of Applicant\n"
)
applicant_addr_title.runs[0].bold = True

# -------------------- SAVE DOCUMENT --------------------
doc.save("output/output.docx")

print("Word document created successfully.")
