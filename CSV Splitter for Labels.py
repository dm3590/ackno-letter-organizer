import csv
import os
import zipfile
from io import BytesIO, StringIO
from flask import Flask, request, render_template_string, send_file
from werkzeug.utils import secure_filename
from datetime import date 
today = date.today()

app = Flask(__name__)

# Set up directories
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
<title>Label CSV Splitter</title>
<h1>Upload a CSV to split</h1>
<form method=post enctype=multipart/form-data>
  <input type=file name=file required>
  <input type=submit value="Split CSV">
</form>
"""

@app.route('/', methods=['GET', 'POST'])
def upload_file():
    if request.method == 'GET':
        return render_template_string(HTML_FORM)

    if 'file' not in request.files:
        return 'No file uploaded', 400

    file = request.files['file']
    if file.filename == '':
        return 'No file selected', 400

    filename = secure_filename(file.filename)
    csv_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(csv_path)

    # Process the CSV
    output_zip = split_csv(csv_path, filename)

    # Return ZIP for download
    return send_file(
        output_zip,
        mimetype='application/zip',
        as_attachment=True,
        download_name='split_csv_files.zip'
    )

def split_csv(csv_path, original_filename):
    """
    Splits a CSV file into multiple smaller CSVs:
      - Keeps the first row (header) for all output CSVs
      - Skips rows 2–31
      - Then groups remaining rows into chunks of 30
      - Handles commas and quotes safely
      - Returns an in-memory ZIP file
    """
    with open(csv_path, newline='', encoding='utf-8') as csvfile:
        reader = list(csv.reader(csvfile))

    if len(reader) <= 31:
        raise ValueError("The CSV has fewer than 31 rows; nothing to split.")

    header = reader[0]          # Keep header row
    data = reader[30:]          # Skip first 30 rows after header

    memory_file = BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for i in range(0, len(data), 30):
            chunk = data[i:i + 30]
            chunk_filename = f"{today}_label_chunk_{(i // 30) + 1}.csv"

            # Create an in-memory text buffer for this chunk
            text_buffer = StringIO()
            writer = csv.writer(text_buffer, quoting=csv.QUOTE_MINIMAL)
            
            # Write header and chunk rows properly quoted
            writer.writerow(header)
            writer.writerows(chunk)

            # Add to ZIP (must encode to bytes)
            zipf.writestr(chunk_filename, text_buffer.getvalue().encode('utf-8'))

    memory_file.seek(0)
    return memory_file

if __name__ == '__main__':
    app.run(debug=True)