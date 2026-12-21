from pypdf import PdfWriter

merger = PdfWriter()

pdf_one = r"C:\Users\daniel.melia\Downloads\Ackno Letters 11.9.26 I.pdf" # Replace before running
pdf_two = r"C:\Users\daniel.melia\Downloads\Ackno Letters 11.9.26 II.pdf"
# pdf_x = r""- whatever; just copy this for other pdfs as needed and add to the "pdfs" tuple below

pdfs = [pdf_one,pdf_two, pdf_three, pdf_four] 

for pdf in pdfs: 
    merger.append(pdf)

merged_name = input("Enter the desired name of the PDF.\n")

merger.write(f"{merged_name}.pdf") 
print("Complete.")
merger.close()