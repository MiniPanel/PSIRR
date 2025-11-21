from flask import Flask, request, send_file
from openpyxl import load_workbook
from openpyxl.styles import Font
import os
import io

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_FILE = os.path.join(BASE_DIR, "PSIR template.xlsx")

@app.route('/')
def index():
    return send_file(os.path.join(BASE_DIR, 'form.html'))

@app.route('/submit_and_download', methods=['POST'])
def submit_and_download():
    data = request.form

    wb = load_workbook(TEMPLATE_FILE)
    ws = wb.active

    uniform_font = Font(name="Calibri", size=11)

    fields = {
        "case_id": "D5",
        "company": "D6",
        "incident_date": "D7",
        "address": "D9",
        "country": "D10",
        "email": "D11",
        "phone": "D12",
        "product_name": "D13",
        "product_number": "D14",
        "serial_number": "D15",
        "personal_injury": "D16",
        "property_damage": "D17",
        "customer_statement": "D19",
        "product_setup": "D21",
        "product_environment": "D24",
        "weather": "D27",
    }

    for field, cell in fields.items():
        ws[cell].value = data.get(field, "")
        ws[cell].font = uniform_font

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="PSIR template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if __name__ == '__main__':
    app.run(debug=True)
