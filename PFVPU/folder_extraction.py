import zipfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
import re
import glob
import os

# === INPUTS ===
docx_folder = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\G&C\PFVPU\data"
excel_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\G&C\PFVPU\data\output.xlsx"
sheet_name = "Sheet 1"

# === EXTRACT CONTENT CONTROLS & CHECKBOXES ===
def extract_content_controls(docx_path):
    data = {}

    with zipfile.ZipFile(docx_path) as docx_zip:
        xml_content = docx_zip.read("word/document.xml")

    tree = ET.fromstring(xml_content)
    ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

    # --- Content controls ---
    for sdt in tree.findall('.//w:sdt', ns):
        alias_elem = sdt.find('.//w:alias', ns)
        text_elems = sdt.findall('.//w:t', ns)
        text = ''.join(t.text for t in text_elems if t.text).strip()

        if alias_elem is not None and text and text != "Click or tap here to enter text.":
            key = alias_elem.attrib.get(
                '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val'
            )
            if key and key not in data:
                data[key] = text

    # --- Checkboxes ---
    pattern = re.compile(r'(☒|☐)\s*(.+)')
    paragraphs = re.findall(pattern, ET.tostring(tree, encoding='unicode'))

    for mark, txt in paragraphs:
        if mark == '☒':
            clean_text = txt.strip()
            if clean_text:
                data[clean_text] = "Yes"

    return data

# === FIND FIRST EMPTY ROW ===
def find_first_empty_row(ws, start_row=3):
    row = start_row
    while True:
        if all(ws.cell(row=row, column=col).value is None
               for col in range(1, ws.max_column + 1)):
            return row
        row += 1

# === WRITE TO EXCEL ===
def write_to_excel(data, ws):
    headers = [cell.value for cell in ws[2]]
    next_row = find_first_empty_row(ws)

    for col_index, header in enumerate(headers, start=1):
        if header in data:
            ws.cell(row=next_row, column=col_index).value = data[header]

# === MAIN ===
def main():
    wb = load_workbook(excel_path)
    ws = wb[sheet_name]

    docx_files = glob.glob(os.path.join(docx_folder, "*.docx"))

    if not docx_files:
        raise FileNotFoundError("No Word documents found in the folder.")

    for docx_file in docx_files:
        print(f"Processing: {os.path.basename(docx_file)}")
        form_data = extract_content_controls(docx_file)
        write_to_excel(form_data, ws)

    wb.save(excel_path)
    print("All documents processed successfully.")

if __name__ == "__main__":
    main()