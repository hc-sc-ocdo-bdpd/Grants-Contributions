"""
Splits repeated-block data (knowledge mobilization products/events, project
delivery sites, and collaborators) out of the wide "Results" sheet in the PFV
results database into three long-format sheets, one row per item instead of
one wide row per project. The original "Results" sheet is never modified.

Every generated row carries the project's "Project ID" (col A) and
"Name of Organization" (col B) from the source row so items can be traced
back to their project and rolled up (e.g. via PivotTable) by project.

The generated sheets are written back into the SAME workbook (SOURCE_PATH).
"""

import re
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles import Font

# === INPUTS ===
SOURCE_PATH = r"C:\Users\JOGILL\OneDrive - HC-SC PHAC-ASPC\Desktop\G&C\PFVPU\data\PFV results database_2526_MASTER.xlsx"
SOURCE_SHEET = "Results"
PROJECT_ID_COL = 1   # A
ORG_NAME_COL = 2     # B

# === QUESTION LOCATIONS ===
# Single source of truth for where each repeated question block lives on the
# "Results" sheet. If the survey template changes (columns inserted/removed,
# a question renumbered), update it here only -- nothing else in the script
# needs to change. `start_col` is the column letter of the FIRST instance's
# first field (e.g. "Q10a name"); `width` is how many columns one instance
# occupies. The number of repeated instances is auto-detected, not hardcoded.
QUESTIONS = {
    "sites_participant": {"qnum": "10", "start_col": "BB", "width": 5},
    "sites_professional": {"qnum": "19", "start_col": "HP", "width": 5},
    "kmb_products": {"qnum": "37", "start_col": "OQ", "width": 5},
    "kmb_events": {"qnum": "38", "start_col": "VO", "width": 5},
    "collaborators": {"qnum": "43", "start_col": "ABQ", "width": 4},
}

GENERATED_SHEETS = ("KMb Products & Events", "Project Sites", "Collaborators")

HEADER_PATTERN = re.compile(r'^Q(\d+)([a-z]*)\s*(.*)$', re.IGNORECASE)


def base_field(header):
    """Strip the 'Q<num><instance letters>' prefix off a header, returning
    (question_number, field_name) so repeated blocks can be matched by
    field name regardless of instance-letter naming (a, b, ... z, aa, ab, ...)."""
    if not header or not isinstance(header, str):
        return None, None
    m = HEADER_PATTERN.match(header.strip())
    if not m:
        return None, None
    qnum, _inst, field = m.groups()
    return qnum, field.strip().lower()


def find_blocks(headers, max_col, start_col_letter, width, qnum_expected):
    """Starting at start_col_letter, count how many consecutive same-shaped
    blocks of `width` columns belong to question `qnum_expected`."""
    start_col = column_index_from_string(start_col_letter)
    first_fields = [base_field(headers[start_col + i])[1] for i in range(width)]

    count = 0
    col = start_col
    while col + width - 1 <= max_col:
        fields_here = []
        ok = True
        for i in range(width):
            qnum, field = base_field(headers[col + i])
            if qnum != qnum_expected:
                ok = False
                break
            fields_here.append(field)
        if not ok or fields_here != first_fields:
            break
        count += 1
        col += width

    return start_col, width, count, first_fields


def locate_questions(headers, max_col):
    """Run find_blocks() for every entry in QUESTIONS, keyed the same way."""
    blocks = {}
    for key, cfg in QUESTIONS.items():
        blocks[key] = find_blocks(headers, max_col, cfg["start_col"], cfg["width"], cfg["qnum"])
        start_col, width, count, fields = blocks[key]
        print(f"{key} (Q{cfg['qnum']}): start={get_column_letter(start_col)}, "
              f"width={width}, instances={count}, fields={fields}")
    return blocks


def extract_instances(data_rows, block, key_field):
    """Yield (data_row, {field_name: value}) for every non-empty instance
    across every data row. data_rows is a list of 0-indexed value tuples
    (one per Excel data row, header row excluded). block is a
    (start_col, width, count, field_names) tuple from locate_questions()."""
    start_col, width, count, field_names = block
    key_pos = field_names.index(key_field)
    for data_row in data_rows:
        for i in range(count):
            block_start = start_col + i * width
            values = [data_row[block_start + j - 1] for j in range(width)]
            if values[key_pos] in (None, ""):
                continue
            yield data_row, dict(zip(field_names, values))


def style_as_table(ws, table_name, n_rows, n_cols):
    if n_rows < 1:
        return
    last_col_letter = get_column_letter(n_cols)
    ref = f"A1:{last_col_letter}{n_rows + 1}"
    table = Table(displayName=table_name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showRowStripes=True
    )
    ws.add_table(table)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.freeze_panes = "A2"


def autosize_columns(ws, n_cols):
    for col_idx in range(1, n_cols + 1):
        letter = get_column_letter(col_idx)
        max_len = max(
            (len(str(cell.value)) for cell in ws[letter] if cell.value is not None),
            default=8,
        )
        ws.column_dimensions[letter].width = min(max_len + 2, 60)


def main():
    # Loaded with data_only=False so formulas in "Results" (e.g. NG12) are
    # preserved as formulas when we save -- this is the workbook we save,
    # back into SOURCE_PATH, adding only the three generated sheets.
    wb = load_workbook(SOURCE_PATH, data_only=False)

    # Re-running this script against a file that already has the derived
    # sheets would collide on sheet/table names. Drop any prior versions
    # first so the script is safe to re-run after source data changes.
    for name in GENERATED_SHEETS:
        if name in wb.sheetnames:
            del wb[name]

    # Separate read-only load with data_only=True purely to pull computed
    # values for building the new sheets; never saved, so it can't alter
    # the original "Results" sheet. Read all rows once via iter_rows --
    # read-only worksheets do not support efficient random .cell() access.
    wb_values = load_workbook(SOURCE_PATH, read_only=True, data_only=True)
    ws_source = wb_values[SOURCE_SHEET]
    all_rows = list(ws_source.iter_rows(values_only=True))
    wb_values.close()

    header_row = all_rows[0]
    data_rows = all_rows[1:]
    max_col = len(header_row)
    headers = [None] + list(header_row)

    blocks = locate_questions(headers, max_col)

    # === Sheet 1: Knowledge Mobilization Products & Events ===
    ws_kmb = wb.create_sheet("KMb Products & Events")
    ws_kmb.append([
        "Project ID", "Name of Organization", "Category", "Item #",
        "Title / Event Name", "Status", "Type", "Audience", "Reach",
    ])
    item_counter = {}
    for row, vals in extract_instances(data_rows, blocks["kmb_products"], "title"):
        pid = row[PROJECT_ID_COL - 1]
        org = row[ORG_NAME_COL - 1]
        item_counter[pid] = item_counter.get(pid, 0) + 1
        ws_kmb.append([
            pid, org, "Product", item_counter[pid],
            vals["title"], vals["status"], vals["type"], vals["audience"], vals["reach"],
        ])
    for row, vals in extract_instances(data_rows, blocks["kmb_events"], "event"):
        pid = row[PROJECT_ID_COL - 1]
        org = row[ORG_NAME_COL - 1]
        item_counter[pid] = item_counter.get(pid, 0) + 1
        ws_kmb.append([
            pid, org, "Event", item_counter[pid],
            vals["event"], vals["status"], vals["type"], vals["audience"], vals["reach"],
        ])
    style_as_table(ws_kmb, "KMbProductsEvents", ws_kmb.max_row - 1, 9)
    autosize_columns(ws_kmb, 9)

    # === Sheet 2: Project Sites ===
    ws_sites = wb.create_sheet("Project Sites")
    ws_sites.append([
        "Project ID", "Name of Organization", "Site Category", "Site #",
        "Site Name", "City", "P/T", "Format", "Reach",
    ])
    site_counter = {}
    for row, vals in extract_instances(data_rows, blocks["sites_participant"], "name"):
        pid = row[PROJECT_ID_COL - 1]
        org = row[ORG_NAME_COL - 1]
        site_counter[pid] = site_counter.get(pid, 0) + 1
        ws_sites.append([
            pid, org, "Participant Site", site_counter[pid],
            vals["name"], vals["city"], vals["p/t"], vals["in person or hybrid"],
            vals["number participants"],
        ])
    for row, vals in extract_instances(data_rows, blocks["sites_professional"], "name"):
        pid = row[PROJECT_ID_COL - 1]
        org = row[ORG_NAME_COL - 1]
        site_counter[pid] = site_counter.get(pid, 0) + 1
        ws_sites.append([
            pid, org, "Professional Site", site_counter[pid],
            vals["name"], vals["city"], vals["p/t"], vals["in person or hybrid"],
            vals["number of professionals"],
        ])
    style_as_table(ws_sites, "ProjectSites", ws_sites.max_row - 1, 9)
    autosize_columns(ws_sites, 9)

    # === Sheet 3: Collaborators ===
    ws_collab = wb.create_sheet("Collaborators")
    ws_collab.append([
        "Project ID", "Name of Organization", "Collaborator #",
        "Collaborator Name", "Sector", "Status", "Role",
    ])
    collab_counter = {}
    for row, vals in extract_instances(data_rows, blocks["collaborators"], "name"):
        pid = row[PROJECT_ID_COL - 1]
        org = row[ORG_NAME_COL - 1]
        collab_counter[pid] = collab_counter.get(pid, 0) + 1
        ws_collab.append([
            pid, org, collab_counter[pid],
            vals["name"], vals["sector"], vals["status"], vals["role"],
        ])
    style_as_table(ws_collab, "Collaborators", ws_collab.max_row - 1, 7)
    autosize_columns(ws_collab, 7)

    wb.save(SOURCE_PATH)
    print(f"\nSaved: {SOURCE_PATH}")
    print(f"  KMb Products & Events: {ws_kmb.max_row - 1} rows")
    print(f"  Project Sites: {ws_sites.max_row - 1} rows")
    print(f"  Collaborators: {ws_collab.max_row - 1} rows")


if __name__ == "__main__":
    main()
