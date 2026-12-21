from pdf2docx import Converter

pdf_file = r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\Manhattan University Alumni Dinner.pdf"  # Path to your PDF file
docx_file = r"C:\Users\daniel.melia\OneDrive - manhattan.edu\Desktop\test.docx"  # Desired path for the output DOCX file

cv = Converter(pdf_file)
try:
    # Convert all pages (start=0, end=None converts the entire PDF)
    cv.convert(docx_file, start=0, end=None)
finally:
    cv.close()