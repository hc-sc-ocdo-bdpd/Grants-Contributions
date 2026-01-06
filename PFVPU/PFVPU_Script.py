import zipfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import re

# === INPUTS ===
docx_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\G&C\PFVPU\data\Test Form PHAC-PFVPU.docx"
excel_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\G&C\PFVPU\data\output.xlsx"
sheet_name = "Sheet 1"  # Change if needed

# === EXTRACT CONTENT CONTROLS & CHECKBOXES ===
def extract_content_controls(docx_path):
    data = {}

    with zipfile.ZipFile(docx_path) as docx_zip:
        xml_content = docx_zip.read("word/document.xml")

    tree = ET.fromstring(xml_content)
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    # Iterate over all content controls
    for sdt in tree.findall('.//w:sdt', ns):
        alias_elem = sdt.find('.//w:alias', ns)
        text_elems = sdt.findall('.//w:t', ns)
        text = ''.join([t.text for t in text_elems if t.text]).strip() if text_elems else ""

        if alias_elem is not None:
            key = alias_elem.attrib.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val')

            # Skip empty or placeholder text
            if text and text != "Click or tap here to enter text.":
                if key not in data:
                    data[key] = text

    # --- Handle checkboxes (not in content controls) ---
    # Look for checked boxes: ☒ or any variation
    # Extract the text after the box
    pattern = re.compile(r'(☒|☐)\s*(.+)')
    paragraphs = re.findall(pattern, ET.tostring(tree, encoding='unicode'))

    for mark, txt in paragraphs:
        if mark == '☒':  # Only take checked boxes
            clean_text = txt.strip()
            if clean_text:
                data[clean_text] = "Yes"  # Store 'Yes' if checked

    return data

# === FIND FIRST EMPTY ROW ===
def find_first_empty_row(ws, start_row=3):
    row = start_row
    while True:
        if all(ws.cell(row=row, column=col).value is None for col in range(1, ws.max_column + 1)):
            return row
        row += 1

# === WRITE TO EXCEL ===
def write_to_excel(data, excel_path, sheet_name="Sheet 1"):
    wb = load_workbook(excel_path)
    ws = wb[sheet_name]

    # Read headers from the second row
    headers = [cell.value for cell in ws[2]]

    # Find first empty row
    next_row = find_first_empty_row(ws, start_row=3)

    # Write values aligned with headers
    for col_index, header in enumerate(headers, start=1):
        value = data.get(header, None)
        if value:
            cell = ws.cell(row=next_row, column=col_index)

            # Handle merged cells
            if hasattr(cell, "coordinate"):
                if getattr(cell, "merged_cells", None):
                    merged_range = [r for r in ws.merged_cells.ranges if cell.coordinate in r]
                    if merged_range:
                        cell = ws[merged_range[0].min_row][merged_range[0].min_col - 1]  # top-left cell
            cell.value = value

    wb.save(excel_path)

# === MAIN ===
form_data = extract_content_controls(docx_path)
write_to_excel(form_data, excel_path, sheet_name)

print("Data transferred successfully (checkboxes handled, merged cells safe).")
