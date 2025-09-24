import unicodedata
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font

# ---------------- NORMALIZATION ----------------
ZWS = "".join(["\u200b", "\u200c", "\u200d", "\ufeff"])  # zero-width + BOM
TRANS = str.maketrans("", "", ZWS + "\u00ad")            # + soft hyphen

def norm(s: str) -> str:
    """Robust normalization for header/key matching."""
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("\xa0", " ")  # NBSP
    s = s.translate(TRANS)
    s = " ".join(s.split())  # collapse whitespace
    return s.strip(" :\t\r\n-—").lower()

# ---------------- TABLE DISCOVERY ----------------
def build_table_mapping(wb, table_defs, allowed_sheets):
    table_mapping = {}
    for table_name, columns in table_defs.items():
        found = False
        for sheet_name in allowed_sheets:
            ws = wb[sheet_name]
            header_row = detect_table_headers(ws, columns)
            if not header_row and len(columns) == 1:
                header_row = loose_find_single_header(ws, columns[0])
            if header_row:
                start_col = find_start_col(ws, columns, header_row)
                num_dummy_rows = count_dummy_rows(ws, header_row, start_col, len(columns))
                table_mapping[table_name] = {
                    "sheet": ws,
                    "header_row": header_row,
                    "start_col": start_col,
                    "num_dummy_rows": num_dummy_rows,
                    "columns": columns,
                }
                print(f"[INFO] Found table '{table_name}' in sheet '{sheet_name}', header row {header_row}")
                found = True
                break
        if not found:
            print(f"[WARNING] Table '{table_name}' not found in {allowed_sheets}")
    return table_mapping

def detect_table_headers(ws, columns):
    expected = [norm(c) for c in columns]
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        row_values = [norm(c.value) for c in row if c.value]
        if all(col in row_values for col in expected):
            print(f"[DEBUG] Matched headers {expected} in row {row[0].row} of sheet '{ws.title}'")
            return row[0].row
    return None

def loose_find_single_header(ws, header_text):
    target = norm(header_text)
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            if norm(ws.cell(row=r, column=c).value) == target:
                print(f"[DEBUG] Found single header '{header_text}' at row {r}, col {c} in sheet '{ws.title}'")
                return r
    return None

def find_start_col(ws, columns, header_row):
    wanted = [norm(c) for c in columns]
    for idx, cell in enumerate(ws[header_row], start=1):
        if norm(cell.value) in wanted:
            return idx
    return 1

def count_dummy_rows(ws, header_row, start_col, ncols):
    last_col = start_col + ncols - 1
    count = 0
    r = header_row + 1
    while r <= ws.max_row:
        if all(ws.cell(row=r, column=c).value in (None, "") for c in range(start_col, last_col + 1)):
            break
        count += 1
        r += 1
    return count

# ---------------- DATA WRITING ----------------
def write_table_data(table_mapping, table_name, data, case_id=None):
    if table_name not in table_mapping:
        print(f"[ERROR] Table {table_name} not found. Skipping.")
        return

    m = table_mapping[table_name]
    ws = m["sheet"]
    header_row = m["header_row"]
    columns = m["columns"]

    # Inject casefile ID for Narrative header
    if table_name == "Narrative" and case_id:
        for cell in ws[header_row]:
            if "narrative for casefile" in norm(cell.value):
                cell.value = f"NARRATIVE FOR CASEFILE {case_id}"
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Map headers -> column indices
    wanted = [norm(c) for c in columns]
    col_index_map = {}
    for col_idx, cell in enumerate(ws[header_row], start=1):
        v = norm(cell.value)
        if v in wanted:
            col_index_map[v] = col_idx
        if table_name == "Narrative" and "narrative for casefile" in v:
            col_index_map["narrative for casefile"] = col_idx

    rows_needed = len(data)
    diff = rows_needed - m["num_dummy_rows"]
    if diff > 0:
        ws.insert_rows(header_row + m["num_dummy_rows"] + 1, diff)
    elif diff < 0:
        ws.delete_rows(header_row + rows_needed + 1, -diff)

    # Write values
    for r_idx, row_data in enumerate(data):
        for col_name, value in row_data.items():
            key = norm(col_name)
            if key in col_index_map:
                cell = ws.cell(row=header_row + 1 + r_idx, column=col_index_map[key], value=value)
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    m["num_dummy_rows"] = rows_needed

# ---------------- FORMATTING ----------------
def adjust_column_and_row_sizes(ws, header_rows: set):
    col_widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                txt = str(cell.value)
                if cell.row in header_rows:
                    cell.font = Font(bold=True)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
                col_widths[cell.column] = max(col_widths.get(cell.column, 0), len(txt))

    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(12, width * 1.2), 80)

    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            if cell.value:
                txt = str(cell.value)
                col_w = ws.column_dimensions[get_column_letter(cell.column)].width or 10
                est_lines = (len(txt) // int(col_w)) + 1
                max_lines = max(max_lines, est_lines)
        ws.row_dimensions[row[0].row].height = max(15, max_lines * 15)

# ---------------- MAIN ----------------
if __name__ == "__main__":
    wb = openpyxl.load_workbook("template.xlsx")

    # ----- Sheet1: AML/Narrative tables -----
    sheet1_name = "Sheet1"
    table_defs_s1 = {
        "LeadInfo": ["AML Rule Information"],
        "AdditionalData": ["Additional Data"],
        "Narrative": ["Narrative For Casefile"],
        "RedFlags": ["Red Flag Name", "Severity", "Link to Details"],
    }
    mapping_s1 = build_table_mapping(wb, table_defs_s1, [sheet1_name])

    # ----- Sheet2: Evidence/Expenses/Sales -----
    sheet2_name = "Sheet2"
    table_defs_s2 = {
        "Expenses": ["Citations"],
        "Sales": ["Narrative For Casefile"],
        "Evidence": ["Evidence Number","Type","Description", "Associated Person","Casefile Link",
                     "Details of Red Flag", "Filters Applied", "Additional Details"],
    }
    mapping_s2 = build_table_mapping(wb, table_defs_s2, [sheet2_name])

    # ========== Example Data ==========
    case_id = "SARPPUS_03461347"

    # Sheet1 data
    leadinfo_rows = [
        {"AML Rule Information": "AML-2105 : Elder Financial Exploitation typology."}
    ]
    additional_rows = [
        {"Additional Data": "Total funds received from elderly customers; number of elderly accounts.Total funds received from elderly customers; number of elderly accounts"}
    ]
    narrative_rows = [
        {"Narrative For Casefile": "This SAR is being filed because:"}
    ]
    redflags_rows = [
        {"Red Flag Name": "Age Disparity with Recipient", "Severity": "Medium", "Link to Details": "age"},
        {"Red Flag Name": "Unusual Transaction Volume", "Severity": "High", "Link to Details": "txn_vol"},
        {"Red Flag Name": "Age Disparity with Recipient", "Severity": "Medium", "Link to Details": "age"}
    ]

    # Sheet2 data
    sales_rows = [
        {"Narrative For Casefile": "On reviewing docs, multiple intermediary accounts were used..."}
    ]
    expenses_rows = [
        {"Citations": "Weekend party story..."}
    ]
    evidence_rows = [
        {"Evidence Number": 1, "Type": "A", "Description": "Doc A",
         "Associated Person": "X", "Casefile Link": "link",
         "Details of Red Flag": "flag", "Filters Applied": "filter",
         "Additional Details": "extra"}
    ] * 8

    # ========== Write to Sheet1 ==========
    write_table_data(mapping_s1, "LeadInfo", leadinfo_rows)
    write_table_data(mapping_s1, "AdditionalData", additional_rows)
    write_table_data(mapping_s1, "Narrative", narrative_rows, case_id=case_id)
    write_table_data(mapping_s1, "RedFlags", redflags_rows)

    # ========== Write to Sheet2 ==========
    write_table_data(mapping_s2, "Sales", sales_rows)
    write_table_data(mapping_s2, "Expenses", expenses_rows)
    write_table_data(mapping_s2, "Evidence", evidence_rows)

    # ========== Format both sheets ==========
    for mappings in [mapping_s1, mapping_s2]:
        per_sheet_headers = {}
        for _, m in mappings.items():
            ws = m["sheet"]
            per_sheet_headers.setdefault(ws.title, set()).add(m["header_row"])
        for sname, header_rows in per_sheet_headers.items():
            adjust_column_and_row_sizes(wb[sname], header_rows)

    wb.save("template.xlsx")
    print("[INFO] Workbook saved successfully for both Sheet1 & Sheet2.")
