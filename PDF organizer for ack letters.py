from flask import Flask, request, render_template_string, send_file
import os
import re
from pypdf import PdfReader, PdfWriter
from werkzeug.utils import secure_filename

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

# Simple HTML upload form
HTML_FORM = """
<!doctype html>
<title>Acknowledgement Letter PDF Organizer</title>
<h1>Upload a PDF to organize</h1>
<form method=post enctype=multipart/form-data>
  <input type=file name=file>
  <input type=submit value=Convert>
</form>
"""

@app.route('/', methods=['GET', 'POST'])
def upload_file():
    if request.method == 'POST':
        if 'file' not in request.files:
            return 'No file uploaded', 400

        file = request.files['file']
        if file.filename == '':
            return 'No file selected', 400

        # Save uploaded file
        filename = secure_filename(file.filename)
        input_pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(input_pdf_path)

        # Create output pdf
        pdf_filename = os.path.splitext(filename)[0] + 'Sorted.pdf'
        output_pdf_path = os.path.join(app.config['OUTPUT_FOLDER'], pdf_filename)
    
        reader = PdfReader(input_pdf_path)

        # Known authors in the desired order
        authors_order = ["Catherine", "Debra", "Michele", "Molly", "Thomas", "William"]

        # Map each author to its index for sorting
        author_index = {name: i for i, name in enumerate(authors_order)}

        def find_author_in_text(page):
            text = page.extract_text() or ""
            for author in authors_order:
                if author.lower() in text.lower():
                    return author
            return None
        
        def extract_dollar_amount(page):
            text = page.extract_text() or ""
            # find first $### or $###.##
            match = re.search(r'\$[\d,]+(?:\.\d{1,2})?', text)
            if not match:
                return 0  # treat missing amount as zero or choose a fallback value
            amount_str = match.group(0).replace("$","").replace(",","")
            return float(amount_str)        

        # Collect (author, page_index) info
        pages_info = []
        for i, page in enumerate(reader.pages):
            author = find_author_in_text(page)
            if author is None:
                # fallback if no author found — push to end or handle separately
                sort_idx = len(authors_order) + i 
                author = "Unknown" 
            else:
                sort_idx = author_index[author]
            amount = extract_dollar_amount(page)
            pages_info.append((sort_idx, author, amount, i))

        # Sort pages based on author order
        pages_info.sort(key=lambda x: (x[0], x[2]))

        from collections import defaultdict
        author_groups = defaultdict(list)
        
        for sort_idx, author, amount, page_idx in pages_info:

            # Split Debi's letters into <=$100 and >$100
            if author == "Debra":
                if amount <= 100:
                    author_groups["Debra Unsigned"].append((page_idx, amount))
                else:
                    author_groups["Debra to Sign"].append((page_idx, amount))
            else: 
                author_groups[author].append((page_idx, amount))
        
        # Sort each group by dollar amount asending
        for group in author_groups:
            author_groups[group].sort(key=lambda x: x[1])

        # Output order
        authors_order_expanded = [
            "Catherine",
            "Debra Unsigned",
            "Debra to Sign",
            "Michele",
            "Molly",
            "Thomas",
            "William",
            "Unknown"
        ]        

        # Write new PDF
        writer = PdfWriter()
        output_page_authors = []

        # Reassemble pages in the correct final order
        final_pages = []
        for author in authors_order_expanded:
            for page_idx, amount in author_groups[author]:
                final_pages.append((author, amount, page_idx))

        # Write pages to output
        for author, amount, page_idx in final_pages:
            writer.add_page(reader.pages[page_idx])
            output_page_authors.append(author)
        
        with open(output_pdf_path, "wb") as f:
            writer.write(f)   

        # Build page ranges
        def build_page_ranges(author_list):
            # Given a list of authors per page in order, produce ranges for each author
            ranges = []
            current_author = author_list[0]
            start_page = 1  # PDF pages are 1-based for users
            for i, author in enumerate(author_list, start=1):
                if author != current_author:
                    # close the previous block
                    ranges.append((current_author, start_page, i-1))
                    current_author = author
                    start_page = i
            # close the last block
            ranges.append((current_author, start_page, len(author_list)))
            return ranges
        
        page_ranges = build_page_ranges(output_page_authors)

        # Print the ranges in the terminal
        print("\nPage Ranges by Author:")
        for author, start, end in page_ranges:
            if start == end:
                print(f"{author}: {start}")
            else:
                print(f"{author}: {start}-{end}")

            # Serve the PDF file for download
        return send_file(output_pdf_path, as_attachment=True)

    return render_template_string(HTML_FORM)

if __name__ == '__main__':
    app.run(debug=True)