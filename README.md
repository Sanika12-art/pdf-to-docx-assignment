# PDF to DOCX Converter

This project recreates a given PDF document into an MS Word (.docx) file
using Python, while preserving structure, spacing, headings, and layout.

## Tech Stack
- Python 3.x
- python-docx
- PyPDF2

## Approach
1. Analyzed the PDF structure and layout manually
2. Extracted text using PyPDF2 for reference
3. Recreated the document layout using python-docx
4. Preserved headings, spacing, alignment, and placeholders
5. Generated a readable MS Word document

## How to Run
```bash
pip install -r requirements.txt
python main.py
