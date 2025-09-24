import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font

# ------------------ NORMALIZATION ------------------

def norm(s):
    """Normalize text for matching headers/keys."""
    if s is None:
        return ""
    return " ".join(str(s).replace("\xa0", " ").split()).lower()

# ------------------ TABLE DISCOVERY HELPERS ------------------

def build_table_mapping(wb, table_defs):
    """
    Scan workbook for each table definition and return mapping.
    Case-insensitive header detection with robust normalization.
    """
    table_mapping = {}
    for table_name, columns in table_defs.items():
        found = False
        for ws in wb.worksheets:
            header_row = detect_table_headers(ws, columns)
            if header_row:
                start_col = find_start_col(ws, columns, header_row)
                num_dummy_rows = count_dummy_rows(ws, header_row, start_col, len(columns))
                table_mapping[table_name] = {
                    "sheet": ws,
                    "header_row": header_row,
                    "start_col": start_col,
                    "num_dummy_rows": num_dummy_rows,
                    "columns": columns
                }
                print(f"[INFO] Found table '{table_name}' in sheet '{ws.title}', header row {header_row}")
                found = True
                break
        if not found:
            print(f"[WARNING] Table '{table_name}' not found in any sheet! Check headers.")
    return table_mapping


def detect_table_headers(ws, columns):
    """
    Detect header row by checking if all expected columns exist in the same row.
    Uses robust normalization (NBSP handling, space collapse).
    """
    expected = [norm(col) for col in columns]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        row_values = [norm(cell.value) for cell in row]
        if all(col in row_values for col in expected):
            return row[0].row
    return None


def find_start_col(ws, columns, header_row):
    """First matching column index in the header row."""
    wanted = [norm(c) for c in columns]
    for idx, cell in enumerate(ws[header_row], start=1):
        if norm(cell.value) in wanted:
            return idx
    return 1


def count_dummy_rows(ws, header_row, start_col, ncols):
    """
    Count existing data rows beneath the header row until an 'empty' row is
    encountered **within the table's own columns** (not the whole sheet).
    """
    last_col = start_col + ncols - 1
    count = 0
    row_idx = header_row + 1
    while row_idx <= ws.max_row:
        # Row is empty if all cells in the table's column span are empty/None/""
        if all((ws.cell(row=row_idx, column=c).value in (None, "")) for c in range(start_col, last_col + 1)):
            break
        count += 1
        row_idx += 1
    return count

# ------------------ DATA WRITING ------------------

def write_table_data(table_mapping, table_name, data):
    """
    Write list of dict rows into the discovered table.
    Keys in each dict are matched to headers with robust normalization.
    """
    if table_name not in table_mapping:
        print(f"[ERROR] Table '{table_name}' not found in workbook. Skipping data write.")
        return

    mapping = table_mapping[table_name]
    ws = mapping["sheet"]
    header_row = mapping["header_row"]
    columns = mapping["columns"]

    # map normalized header text -> column index
    wanted = [norm(c) for c in columns]
    col_index_map = {}
    for col_idx, cell in enumerate(ws[header_row], start=1):
        key = norm(cell.value)
        if key in wanted:
            col_index_map[key] = col_idx

    if not col_index_map:
        print(f"[ERROR] No matching headers found in '{table_name}' at row {header_row}.")
        return

    rows_needed = len(data)
    dummy_rows = mapping["num_dummy_rows"]
    diff = rows_needed - dummy_rows

    if diff > 0:
        ws.insert_rows(header_row + dummy_rows + 1, diff)
    elif diff < 0:
        ws.delete_rows(header_row + rows_needed + 1, -diff)

    # write values
    for r_idx, row_data in enumerate(data):
        for col_name, value in row_data.items():
            key = norm(col_name)
            if key in col_index_map:
                ws.cell(
                    row=header_row + 1 + r_idx,
                    column=col_index_map[key],
                    value=value
                )

    # update stored count
    mapping["num_dummy_rows"] = rows_needed

# ------------------ FORMATTING ------------------

def adjust_column_and_row_sizes(ws, header_row=None):
    """Auto-wrap and size; bold/center headers."""
    col_widths = {}

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                value = str(cell.value)

                if header_row and cell.row == header_row:
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    cell.font = Font(bold=True)
                else:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")

                col_widths[cell.column] = max(col_widths.get(cell.column, 0), len(value))

    for col_idx, width in col_widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(max(12, width * 1.2), 100)

    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            if cell.value:
                value = str(cell.value)
                col_width = ws.column_dimensions[get_column_letter(cell.column)].width or 10
                est_lines = (len(value) // int(col_width)) + 1
                max_lines = max(max_lines, est_lines)
        ws.row_dimensions[row[0].row].height = max(15, max_lines * 15)

# ------------------ MAIN ------------------

if __name__ == "__main__":
    wb = openpyxl.load_workbook("template.xlsx")

    # EXACT headers expected in your file (matching screenshot; case/spacing now tolerant)
    table_defs = {
        "LeadInfo": ["AML Rule Information"],
        "AdditionalData": ["Additional Data"],
        "Narrative": ["Narrative For Casefile"],
        "RedFlags": ["Red Flag Name", "Severity", "Link to Details"],
    }

    table_mapping = build_table_mapping(wb, table_defs)

    # ----- sample data (replace with your pipeline inputs) -----
    case_id = "SARPPUS_03461347"
    leadinfo_rows = [{"AML Rule Information":
                      "AML-2105 : This rule informs us about the typology being “Elder Financial Exploitation”."}]
    addldata_rows = [{"Additional Data":
                      "Alert Timeframe:\n• Total funds received from elderly customers;\n• Number of elderly accounts and their account numbers."}]
    narrative_rows = [{"Narrative For Casefile":
                       f"NARRATIVE FOR CASEFILE {case_id}\n\n On reviewing the submitted documents ... consistent with money laundering typologies."}]
    redflags_rows = [
        {"Red Flag Name": "Age Disparity with Recipient", "Severity": "Medium", "Link to Details": "age"},
        {"Red Flag Name": "Unusual Transaction Volume", "Severity": "High", "Link to Details": "txn_vol"},
        {"Red Flag Name": "Frequent Cross-Border Transfers", "Severity": "High", "Link to Details": "intl_xfer"},
        {"Red Flag Name": "Multiple Linked Accounts", "Severity": "Medium", "Link to Details": "linked_accts"},
        {"Red Flag Name": "Missing Supporting Invoices", "Severity": "Low", "Link to Details": "docs_missing"},
    ]
    # -----------------------------------------------------------

    write_table_data(table_mapping, "LeadInfo", leadinfo_rows)
    write_table_data(table_mapping, "AdditionalData", addldata_rows)
    write_table_data(table_mapping, "Narrative", narrative_rows)
    write_table_data(table_mapping, "RedFlags", redflags_rows)

    # formatting per table
    for _, mapping in table_mapping.items():
        adjust_column_and_row_sizes(mapping["sheet"], mapping["header_row"])

    wb.save("template.xlsx")
    print("[INFO] Workbook saved successfully.")
