import zipfile
import shutil
import os
import tempfile
from lxml import etree

def write_text_in_richtext_controls(input_docx, output_docx, text="This is test text"):
    # Create a unique temporary folder
    temp_dir = tempfile.mkdtemp()

    try:
        # Unzip the .docx file
        with zipfile.ZipFile(input_docx, 'r') as zip_ref:
            zip_ref.extractall(temp_dir)

        document_path = os.path.join(temp_dir, "word", "document.xml")

        # Parse the XML of the document
        tree = etree.parse(document_path)
        root = tree.getroot()

        # Word XML namespace
        namespaces = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

        # Find all content controls (rich text boxes are <w:sdt>)
        controls = root.findall(".//w:sdt", namespaces)

        counter = 1
        for ctrl in controls:
            # Find all <w:t> text elements inside the control
            texts = ctrl.findall(".//w:t", namespaces)
            for t in texts:
                t.text = f"{text} {counter}"  # write unique text (Test 1, Test 2, etc.)
            counter += 1

        # Save modified XML back into document.xml
        tree.write(document_path, xml_declaration=True, encoding='UTF-8', standalone="yes")

        # Repack everything back into a new .docx file
        with zipfile.ZipFile(output_docx, 'w') as docx_out:
            for foldername, subfolders, filenames in os.walk(temp_dir):
                for filename in filenames:
                    filepath = os.path.join(foldername, filename)
                    archive_path = os.path.relpath(filepath, temp_dir)
                    docx_out.write(filepath, archive_path)

    finally:
        # Cleanup temp files safely
        try:
            shutil.rmtree(temp_dir)
        except PermissionError:
            print(f"⚠ Could not delete temp folder {temp_dir}, some files may be locked.")

    print(f"✅ Updated file saved as: {output_docx}")


# Run it on your file
input_file = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\OHAF\Stream 1- Performance Measurement Reporting Template.docx"
output_file = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\OHAF\Stream 1- Performance Measurement Reporting Template_Filled_UPDATED.docx"

write_text_in_richtext_controls(input_file, output_file, text="Test content")