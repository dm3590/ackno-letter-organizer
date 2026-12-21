from flask import Flask, request, render_template_string, send_file
from pdf2docx import Converter
import os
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
<title>PDF to Word Converter</title>
<h1>Upload a PDF to convert</h1>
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
        pdf_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(pdf_path)

        # Create output docx path
        docx_filename = os.path.splitext(filename)[0] + '.docx'
        docx_path = os.path.join(app.config['OUTPUT_FOLDER'], docx_filename)

        # Convert PDF to DOCX
        try:
            cv = Converter(pdf_path)
            cv.convert(docx_path, start = 0, end=None)  # By default converts all pages
            cv.close()
        except Exception as e:
            return f"Conversion failed: {e}", 500

        # Serve the DOCX file for download
        return send_file(docx_path, as_attachment=True)

    return render_template_string(HTML_FORM)

if __name__ == '__main__':
    app.run(debug=True)