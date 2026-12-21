from flask import Flask, request, render_template_string, send_file
from pypdf import PdfReader, PdfWriter
import os, re, zipfile
from io import BytesIO

app = Flask(__name__)

UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'outputs'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['OUTPUT_FOLDER'] = OUTPUT_FOLDER

HTML_FORM = """
<!doctype html>
<title>PDF Letter Splitter</title>
<h2>Upload a multi-letter PDF to split by recipient</h2>
<form method=post enctype=multipart/form-data>
  <input type=file name=file required>
  <input type=submit value="Split PDF">
</form>
"""

import re

import re

def extract_recipient_name(page_text, page_num):
    """
    Extracts recipient name from a page of text following a date.
    Cleans output so filenames are always valid.
    """
    import re

    # Normalize spacing and line breaks
    text = page_text.strip().replace('\r', '')
    text = re.sub(r'\s+', ' ', text)  # collapse all whitespace into single spaces

    # Improved date pattern (more tolerant of spacing and non-breaking spaces)
    date_pattern = r"(?i)\b(January|February|March|April|May|June|July|August|September|October|November|December)\b\s*\d{1,2},\s*\d{4}"
    date_match = re.search(date_pattern, text)

    if date_match:
        # Get the portion of text after the date
        post_date_text = text[date_match.end():]

        # Split back into lines (approximate, since we collapsed whitespace)
        lines = re.split(r'[.;!?]\s+|\n', post_date_text)

        for line in lines:
            line = line.strip()
            if not line:
                continue
            # Match a name line (Mr./Ms./Dr. etc.)
            name_pattern = r"^(?:Mr\.|Mrs\.|Ms\.|Miss|Dr\.)?\s*[A-Z][a-z]+(?:\s[A-Z]\.)?(?:\s[A-Z][a-z]+)+$"
            if re.match(name_pattern, line):
                clean_name = re.sub(r"[^\w\-]+", "_", line)
                print(f"✅ Page {page_num+1}: Found name '{line}'")
                return f"{clean_name}.pdf"

    # Debug: print page text snippet if no match
    print(f"⚠️ Page {page_num+1}: No date or name found.")
    print("Text snippet:", repr(page_text[:200]))

    # Fallback
    return f"Letter_{page_num + 1}.pdf"

@app.route("/", methods=["GET", "POST"])
def upload_file():
    if request.method == "POST":
        file = request.files["file"]
        if not file or not file.filename.endswith(".pdf"):
            return "Please upload a valid PDF file."

        pdf_path = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(pdf_path)

        reader = PdfReader(pdf_path)
        zip_buffer = BytesIO()

        with zipfile.ZipFile(zip_buffer, "w") as zipf:
            for i, page in enumerate(reader.pages):
                writer = PdfWriter()
                writer.add_page(page)

                # Extract name from page text
                text = page.extract_text() or ""
                output_filename = extract_recipient_name(text, i)
                output_path = os.path.join(OUTPUT_FOLDER, output_filename)

                # Write the one-page PDF
                with open(output_path, "wb") as output_file:
                    writer.write(output_file)

                # Add it to the zip
                zipf.write(output_path, arcname=output_filename)

        zip_buffer.seek(0)
        zip_filename = os.path.splitext(file.filename)[0] + "_split.zip"

        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name=zip_filename,
            mimetype="application/zip"
        )

    return render_template_string(HTML_FORM)


if __name__ == "__main__":
    app.run(debug=True)