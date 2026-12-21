import pandas as pd
from flask import Flask, request, render_template_string, send_file
import os
from werkzeug.utils import secure_filename
from openpyxl import Workbook

app = Flask(__name__) # used Flask so I could upload multiple sheets at once as needed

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
<title>Call Upload Sheet Creator</title>
<h1>Upload a call sheet</h1>
<form method=post enctype=multipart/form-data>
  <input type=file name=file>
  <input type=submit value=Create>
</form>
"""

tab_messages = {
    "Spoke To": "Thanked donor for recent gift",
    "Left Message": "Left Message thanking donor for recent gift",
    "Unable to Reach": "Student attempted to call donor to thank them for recent gift but was unable to speak to them or leave a message"
}

output_columns = ["ID #", "Addressee", "Date", "Message", "Solicitor", "Notes"] # columns that appear on the upload sheet

def build_tab(source_df, message):
    return pd.DataFrame({
        "ID #": source_df["Constituent ID"].values,
        "Addressee": source_df["Addressee"].values,
        "Date": source_df["Call Date"].values,
        "Message": message,
        "Solicitor": "Student Caller",
        "Notes": source_df["Notes"].values
    })

def write_tab(ws,df):
    ws.append(output_columns)
    for row in df.itertuples(index=False):
        ws.append(list(row))    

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
        input_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(input_path)

        # Create output sheet
        output_sheet_filename = os.path.splitext(filename)[0] + ' Upload Sheet.xlsx' # Called upload sheet for Claudia's benefit
        output_path = os.path.join(app.config['OUTPUT_FOLDER'], output_sheet_filename)
        
        df = pd.read_excel(input_path)

        spoke_to = df["Spoke To?"].astype(str).str.strip().str.title() # Make sure none of these things throw any errors
        left_message = df["Left Message?"].astype(str).str.strip().str.title()

        spoke_to_df = df[spoke_to == "Yes"]
        left_message_df = df[left_message == "Yes"]
        unable_to_reach_df = df[(spoke_to == "No") & (left_message == "No")]

        wb = Workbook()
        wb.remove(wb.active) # Remove the default sheet

        for tab_name, subset in [
            ("Spoke To", spoke_to_df),
            ("Left Message", left_message_df),
            ("Unable to Reach", unable_to_reach_df)
        ]:
            ws = wb.create_sheet(title=tab_name)
            tab_df = build_tab(subset,tab_messages[tab_name])
            write_tab(ws,tab_df)
        
        wb.save(output_path)

        return send_file(output_path,as_attachment=True,download_name=output_sheet_filename)
    
    return render_template_string(HTML_FORM)
    
if __name__ == '__main__':
    app.run(debug=True)