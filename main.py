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


# Applicant Address Details
doc.add_paragraph("1 Address\n").runs[0].bold = True

reg_addr = doc.add_paragraph("REGISTERED ADDRESS:\n")
reg_addr.runs[0].bold = True
doc.add_paragraph("{{branch_address}}\n")

corr_addr = doc.add_paragraph("CORRESPONDENCE BRANCH ADDRESS:\n")
corr_addr.runs[0].bold = True
doc.add_paragraph("{{branch_address}}\n")

doc.add_paragraph("Telephone No. {{mobile}}")
doc.add_paragraph("Mobile No.")
doc.add_paragraph("Email ID info@kslegal.co.in")


# -------------------- OPPOSITE PARTY --------------------
opp_title = doc.add_paragraph(
    "\n2 Name, Address and Contact details of Opposite Party:\n"
    "Address and contact details of Defendant/s\n"
)
opp_title.runs[0].bold = True

name_label = doc.add_paragraph("Name ")
name_label.runs[0].bold = True
doc.add_paragraph("{{customer_name}}\n")


# -------------------- OPPOSITE PARTY ADDRESS --------------------
addr_title = doc.add_paragraph("Address\n")
addr_title.runs[0].bold = True

reg_addr = doc.add_paragraph("REGISTERED ADDRESS:\n")
reg_addr.runs[0].bold = True
doc.add_paragraph(
    "{% if address1 and address1 != \"\" %}{{address1}} {% else %} ________________ {% endif %}\n"
)

corr_addr = doc.add_paragraph("CORRESPONDENCE ADDRESS:\n")
corr_addr.runs[0].bold = True
doc.add_paragraph(
    "{% if address1 and address1 != \"\" %}{{address1}} {% else %} ________________ {% endif %}\n"
)

doc.add_paragraph("Telephone No.")
doc.add_paragraph("Mobile No.")
doc.add_paragraph("Email ID")

# -------------------- DETAILS OF DISPUTE --------------------
dispute_title = doc.add_paragraph("\nDETAILS OF DISPUTE:\n")
dispute_title.runs[0].bold = True

rules = doc.add_paragraph(
    "THE COMM. COURTS (PRE-INSTITUTION………SETTLEMENT) RULES,2018\n"
)
rules.runs[0].bold = True

doc.add_paragraph(
    "Nature of disputes as per section 2(1)(c) of the Commercial Courts Act, 2015 (4 of 2016):"
)


# -------------------- SAVE DOCUMENT --------------------
doc.save("output/output.docx")

print("Word document created successfully.")
