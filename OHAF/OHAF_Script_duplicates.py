import zipfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook

# INPUTS 
docx_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\OHAF\Stream 1- Performance Measurement Reporting Template_Filled_UPDATED.docx"
excel_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\OHAF\S1 program reporting data.xlsx"
sheet_name = "Sheet1"  # Change to sheet name

# === EXTRACT CONTENT CONTROLS ===
def extract_content_controls(docx_path):
    with zipfile.ZipFile(docx_path) as docx_zip:
        xml_content = docx_zip.read("word/document.xml")
    
    tree = ET.fromstring(xml_content)
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    data = {}
    for sdt in tree.findall('.//w:sdt', ns):
        alias_elem = sdt.find('.//w:alias', ns)
        text_elems = sdt.findall('.//w:t', ns)
        text = ''.join([t.text for t in text_elems if t.text])

        if alias_elem is not None:
            key = alias_elem.attrib.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')

            # Normalize text
            cleaned_text = text.strip() if text else ""

            # Skip empty or placeholder text
            if cleaned_text and cleaned_text != "Click or tap here to enter text.":
                if key not in data:
                    data[key] = []
                data[key].append(cleaned_text)
    return data

# === FIND FIRST EMPTY ROW ===
def find_first_empty_row(ws, start_row=3):
    """Find the first empty row by checking if all cells are None from headers onward."""
    row = start_row
    while True:
        if all(ws.cell(row=row, column=col).value is None for col in range(1, ws.max_column + 1)):
            return row
        row += 1

# === WRITE TO EXCEL ===
def write_to_excel(data, excel_path, sheet_name="Sheet1"):
    wb = load_workbook(excel_path)
    ws = wb[sheet_name]

    # Read headers from the second row
    headers = [cell.value for cell in ws[2]]

    # Find starting row (first completely empty row from row 3 downward)
    next_row = find_first_empty_row(ws, start_row=3)

    # Find max number of rows we may need (in case multiple values exist per tag)
    max_repeats = max((len(values) for values in data.values()), default=1)

    for i in range(max_repeats):  # Each loop writes one row
        row_values = []
        empty_row = True

        for header in headers:
            values = data.get(header, [])
            value = values[i] if i < len(values) else None
            row_values.append(value)
            if value:
                empty_row = False

        # Only write row if at least one cell has data
        if not empty_row:
            for col_index, value in enumerate(row_values, start=1):
                if value:
                    ws.cell(row=next_row, column=col_index, value=value)
            next_row += 1

    wb.save(excel_path)

# === USAGE ===
form_data = extract_content_controls(docx_path)
write_to_excel(form_data, excel_path, sheet_name)

print("✅ Data transferred successfully (handles duplicates by writing to new rows).")