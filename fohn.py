from flask import Flask, request, render_template_string
from openpyxl import load_workbook
import re
import shutil
import os

app = Flask(__name__)

# Styled HTML form template
form_html = """
<!doctype html>
<html>
<head>
    <title>Submit Property Information</title>
    <style>
        body {
            font-family: Arial, sans-serif;
            background-color: #f4f7f8;
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
            margin: 0;
        }
        .form-container {
            background: #fff;
            padding: 20px 30px;
            border-radius: 8px;
            box-shadow: 0 4px 8px rgba(0,0,0,0.1);
            width: 350px;
        }
        h2 {
            text-align: center;
            margin-bottom: 20px;
            color: #333;
        }
        label {
            font-weight: bold;
            display: block;
            margin-bottom: 5px;
            color: #555;
        }
        input[type="text"], select {
            width: 100%;
            padding: 8px;
            margin-bottom: 15px;
            border: 1px solid #ccc;
            border-radius: 4px;
            font-size: 14px;
        }
        input[type="submit"] {
            width: 100%;
            padding: 10px;
            background-color: #007bff;
            color: white;
            border: none;
            border-radius: 4px;
            font-size: 16px;
            cursor: pointer;
        }
        input[type="submit"]:hover {
            background-color: #0056b3;
        }
    </style>
</head>
<body>
    <div class="form-container">
        <h2>Submit Property Information</h2>
        <form method="post">
            <label for="company">Company Name:</label>
            <input type="text" name="company" id="company" required>

            <label for="properties">Property Name(s):</label>
            <input type="text" name="properties" id="properties" required>

            <label for="setup">Active Building Setup:</label>
            <select name="setup" id="setup">
                <option value="Basic">Basic</option>
                <option value="Concierge+Pro">Concierge+Pro</option>
                <option value="Essential">Essential</option>
            </select>

            <input type="submit" value="Submit">
        </form>
    </div>
</body>
</html>
"""

@app.route('/', methods=['GET', 'POST'])
def submit_form():
    if request.method == 'POST':
        company = request.form['company']
        properties = request.form['properties']
        setup = request.form['setup']

        # Sanitize company name for filename
        safe_company_name = re.sub(r'[^\w\-]', '_', company)
        output_dir = "generated_files"
        os.makedirs(output_dir, exist_ok=True)
        output_file = os.path.join(output_dir, f"{safe_company_name}.xlsx")

        template_file = "FRONT OFFICE HANDOFF NOTES 2025 - Copy.xlsx"

        try:
            shutil.copy(template_file, output_file)
            wb = load_workbook(output_file)

            if "MENU" in wb.sheetnames:
                ws = wb["MENU"]
                ws["C6"] = company       # PMC NAME
                ws["B12"] = properties   # LIST OF PROPERTIES
                ws["D19"] = setup        # SERVICES SETUP TYPE

            wb.save(output_file)
            return f"<h3>✅ File '{output_file}' created successfully.</h3>"

        except Exception as e:
            return f"<h3>❌ Error: {str(e)}</h3>"

    return render_template_string(form_html)

if __name__ == '__main__':
    app.run(debug=True)
