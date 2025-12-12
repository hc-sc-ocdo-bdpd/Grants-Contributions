# OHAF Scripts

This folder contains scripts for extracting data from performance measurement reporting templates and transferring the data to Excel spreadsheets.

## Files Overview

### 1. OHAF_Script.py
**Purpose**: Extracts data from Word content controls and writes ONE row to Excel, ignoring duplicate control tags.

**Use when**: You have a form with unique fields and want to transfer data to a single Excel row.

**Key Features**:
- Extracts content from Word document content controls
- Skips empty fields and placeholder text ("Click or tap here to enter text.")
- Ignores duplicate content control tags (keeps only first occurrence)
- Writes to the first empty row in Excel

### 2. OHAF_Script_duplicates.py
**Purpose**: Extracts data from Word content controls and writes MULTIPLE rows to Excel when duplicate tags exist.

**Use when**: Your Word document has multiple content controls with the same alias/tag, and you want to capture all instances.

**Key Features**:
- Captures all values from duplicate content control tags
- Writes each set of values as a separate row in Excel
- Useful for forms with repeating sections or multi-entry fields

### 3. Rich_Text_Filler.py
**Purpose**: Utility script to fill all content controls in a Word document with test data.

**Use when**: You need to test your extraction scripts or create sample filled forms.

**Key Features**:
- Writes test text into all content controls in a Word document
- Numbers each control sequentially (Test content 1, Test content 2, etc.)
- Creates a new output file without modifying the original
- Useful for QA and testing workflows

## Setup Instructions

### Prerequisites
1. Python 3.7 or higher installed
2. Required packages installed (see main requirements.txt)
3. Word document (.docx) with content controls that have aliases/tags
4. Excel workbook (.xlsx) with headers in row 2

### Installation
```bash
# From the repository root
pip install -r requirements.txt
```

## How to Use

### For OHAF_Script.py or OHAF_Script_duplicates.py

1. **Open the script** in your text editor or IDE

2. **Update the file paths** at the top of the script:

```python
# INPUTS 
docx_path = r"C:\path\to\your\document.docx"
excel_path = r"C:\path\to\your\spreadsheet.xlsx"
sheet_name = "Sheet1"  # Change to your sheet name
```

3. **Ensure your Word document** has:
   - Content controls with aliases/tags that match your Excel headers
   - Example: If Excel header is "Project Name", the content control alias should be "Project Name"

4. **Ensure your Excel file** has:
   - Headers in row 2
   - Data will be written starting from row 3
   - Column headers that match content control aliases

5. **Run the script**:
```bash
python OHAF/OHAF_Script.py
# or
python OHAF/OHAF_Script_duplicates.py
```

6. **Check the output**: You should see:
```
✅ Data transferred successfully (duplicates ignored, only one row written).
```

### For Rich_Text_Filler.py

1. **Open the script** and update the paths:

```python
input_file = r"C:\path\to\your\template.docx"
output_file = r"C:\path\to\your\filled_template.docx"
```

2. **Optional**: Change the test text:
```python
write_text_in_richtext_controls(input_file, output_file, text="Custom test text")
```

3. **Run the script**:
```bash
python OHAF/Rich_Text_Filler.py
```

4. **Output**: A new Word document with all content controls filled with test data

## Configuration Options

### Changing the Test Text (Rich_Text_Filler.py)
```python
# Default
write_text_in_richtext_controls(input_file, output_file, text="Test content")

# Custom
write_text_in_richtext_controls(input_file, output_file, text="My custom text")
```

### Changing the Starting Row
If your Excel data doesn't start at row 3, modify the `find_first_empty_row()` function call:

```python
# Default (row 3)
next_row = find_first_empty_row(ws, start_row=3)

# Custom (e.g., row 5)
next_row = find_first_empty_row(ws, start_row=5)
```

### Handling Different Header Rows
If your headers are not in row 2, change:

```python
# Default (row 2)
headers = [cell.value for cell in ws[2]]

# Custom (e.g., row 1)
headers = [cell.value for cell in ws[1]]
```

## Troubleshooting

### Issue: "No such file or directory"
**Solution**: Check that your file paths are correct and use raw strings (prefix with `r`)

### Issue: Script runs but no data appears in Excel
**Possible causes**:
- Content control aliases don't match Excel headers exactly
- Excel file is open in another program (close it first)
- Headers are not in row 2 (adjust as shown above)

### Issue: "KeyError" or missing data
**Solution**: 
- Verify content control aliases in Word match Excel column headers exactly (case-sensitive)
- Ensure content controls have aliases/tags set (not just titles)

### Issue: Permission Error when deleting temp folder (Rich_Text_Filler.py)
**Solution**: This is a warning only. The script still works, but temp files may remain. Close any Word documents and try again.

## Word Document Requirements

### Setting Content Control Aliases
1. In Word, enable Developer tab (File > Options > Customize Ribbon > Developer)
2. Click on a content control
3. Click "Properties" in the Developer tab
4. Set the "Tag" or "Alias" field to match your Excel header
5. Click OK

### Recommended Content Control Setup
- Use descriptive, unique aliases
- Match Excel headers exactly (including capitalization and spaces)
- Avoid special characters in aliases
- Test with a small sample first

## Excel Requirements

- **File format**: .xlsx (not .xls)
- **Headers**: Must be in row 2 by default
- **Column names**: Must match Word content control aliases exactly
- **File state**: Must be closed when running the script

## Example Workflow

1. Create Word template with content controls
2. Set aliases on each content control
3. Create Excel file with matching headers in row 2
4. Use `Rich_Text_Filler.py` to create a test document
5. Run `OHAF_Script.py` to verify data transfer works
6. Use on actual filled forms