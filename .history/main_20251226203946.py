from PyPDF2 import PdfReader

# Path to input PDF
pdf_path = "input/django_assignment.pdf"

reader = PdfReader(pdf_path)

full_text = ""

for page in reader.pages:
    text = page.extract_text()
    if text:
        full_text += text + "\n"

print(full_text)
