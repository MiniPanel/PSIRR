from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# Mapping keys (form names) to Excel cells
FIELD_TO_CELL = {
'elevated_case': 'D5',
'company': 'D6',
'incident_date': 'D7',
'address': 'D9',
'country': 'D10',
'email': 'D11',
'phone': 'D12',
'product_name': 'D13',
'product_number': 'D14',
'serial_number': 'D15',
'personal_injury': 'D16',
'property_damage': 'D17',
'customer_statement': 'D19',
'product_setup': 'D21',
'product_environment': 'D24',
'weather': 'D27',
}




def write_to_excel(template_path: str, output_path: str, data: dict):
"""Open template, write values according to mapping, save to output_path."""
wb = load_workbook(template_path)
ws = wb.active


for field, cell in FIELD_TO_CELL.items():
if field in data:
value = data[field]
# If it's a date string from HTML input (YYYY-MM-DD), optionally reformat
ws[cell] = value


wb.save(output_path)




if __name__ == '__main__':
# quick local test
sample = {k: f"test_{k}" for k in FIELD_TO_CELL}
write_to_excel('template.xlsx', 'output.xlsx', sample)
print('Wrote output.xlsx')