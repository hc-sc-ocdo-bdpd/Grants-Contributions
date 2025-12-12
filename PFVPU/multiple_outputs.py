import zipfile
import xml.etree.ElementTree as ET
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import re
import os

# === INPUTS ===
docx_path = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\PHAC-PFVPU\Test Form PHAC-PFVPU.docx"

# Define multiple output destinations
# Format: (excel_path, sheet_name)
output_destinations = [
    (r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\PHAC-PFVPU\output.xlsx", "Sheet 1"),
    (r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\PHAC-PFVPU\output.xlsx", "Sheet 2"),
    (r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\PHAC-PFVPU\output2.xlsx", "Data"),
]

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
    """Write data to a specific Excel file and sheet"""
    try:
        # Check if file exists
        if not os.path.exists(excel_path):
            print(f"  ⚠ Warning: File does not exist: {excel_path}")
            return False
        
        wb = load_workbook(excel_path)
        
        # Check if sheet exists
        if sheet_name not in wb.sheetnames:
            print(f"  ⚠ Warning: Sheet '{sheet_name}' does not exist in {os.path.basename(excel_path)}")
            print(f"    Available sheets: {', '.join(wb.sheetnames)}")
            return False
        
        ws = wb[sheet_name]

        # Read headers from the second row
        headers = [cell.value for cell in ws[2]]

        # Find first empty row
        next_row = find_first_empty_row(ws, start_row=3)

        # Write values aligned with headers
        written_count = 0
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
                written_count += 1

        wb.save(excel_path)
        print(f"  ✓ Wrote {written_count} values to row {next_row}")
        return True
        
    except Exception as e:
        print(f"  ✗ Error writing to {os.path.basename(excel_path)}, sheet '{sheet_name}': {str(e)}")
        return False

# === WRITE TO MULTIPLE DESTINATIONS ===
def write_to_multiple_destinations(data, destinations):
    """Write data to multiple Excel files and sheets"""
    success_count = 0
    
    print(f"\nWriting to {len(destinations)} destination(s)...")
    
    for excel_path, sheet_name in destinations:
        print(f"\n→ {os.path.basename(excel_path)} / '{sheet_name}'")
        
        if write_to_excel(data, excel_path, sheet_name):
            success_count += 1
    
    return success_count

# === MAIN ===
print("="*60)
print("DOCX TO MULTIPLE EXCEL FILES")
print("="*60)

# Extract data from Word document
print(f"\nExtracting data from: {os.path.basename(docx_path)}")
form_data = extract_content_controls(docx_path)
print(f"✓ Extracted {len(form_data)} field(s)")

# Write to all destinations
success_count = write_to_multiple_destinations(form_data, output_destinations)

# Summary
print("\n" + "="*60)
print("SUMMARY")
print("="*60)
print(f"Total destinations: {len(output_destinations)}")
print(f"Successfully written: {success_count}")
print(f"Failed: {len(output_destinations) - success_count}")
print("="*60)

if success_count == len(output_destinations):
    print("✓ All data transferred successfully!")
elif success_count > 0:
    print("⚠ Data partially transferred (some destinations failed)")
else:
    print("✗ Failed to write to any destination")