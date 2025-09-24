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


# ---------------- HELPERS ----------------
def write_single_column(ws, label_text, value, case_id=None):
    """Find a label row and write value in the next row.
       Special handling for Narrative with case_id.
    """
    target = norm(label_text)
    for r in range(1, ws.max_row + 1):
        if norm(ws.cell(row=r, column=1).value) == target:
            if case_id and "narrative for casefile" in target:
                # Update header with case_id
                ws.cell(row=r, column=1).value = f"Narrative For Casefile {case_id}"
                ws.cell(row=r, column=1).font = Font(bold=True)
                ws.cell(row=r, column=1).alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )

                # Only narrative text goes below
                ws.cell(row=r + 1, column=1, value=value).alignment = Alignment(
                    wrap_text=True, vertical="top"
                )
            else:
                # Default behavior
                ws.cell(row=r + 1, column=1, value=value).alignment = Alignment(
                    wrap_text=True, vertical="top"
                )
            return True
    print(f"[WARNING] Label '{label_text}' not found in sheet '{ws.title}'")
    return False


def write_table(ws, header_row, data):
    """Write multi-column tables like RedFlags or Evidence."""
    headers = [norm(c.value) for c in ws[header_row] if c.value]
    col_index_map = {h: i + 1 for i, h in enumerate(headers)}

    # Start writing just below header row
    for r_idx, row_data in enumerate(data, start=1):
        for col_name, value in row_data.items():
            key = norm(col_name)
            if key in col_index_map:
                col_idx = col_index_map[key]
                cell = ws.cell(row=header_row + r_idx, column=col_idx, value=value)
                cell.alignment = Alignment(wrap_text=True, vertical="top")


def adjust_column_and_row_sizes(ws):
    """Auto adjust column widths and row heights."""
    col_widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value:
                txt = str(cell.value)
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

    # ----- Sheet1 -----
    ws1 = wb["Sheet1"]
    case_id = "SARPPUS_03461347"

    write_single_column(ws1, "AML Rule Information", "AML-2105 : Elder Financial Exploitation typology.")
    write_single_column(ws1, "Additional Data", "Total funds received from elderly customers.")
    write_single_column(ws1, "Narrative For Casefile", "This SAR is being filed because unusual activity was detected.", case_id=case_id)

    # Red Flags (multi-column table)
    write_table(ws1, 15, [
        {"Red Flag Name": "Age Disparity with Recipient", "Severity": "Medium", "Link to Details": "age"},
        {"Red Flag Name": "Unusual Transaction Volume", "Severity": "High", "Link to Details": "txn_vol"},
    ]
    )

    # ----- Sheet2 -----
    ws2 = wb["Sheet2"]

    # Evidence (multi-column table)
    write_table(ws2, 2, [
        {"Evidence Number": 1, "Type": "A", "Description": "Doc A", "Associated Person": "John Doe",
         "Casefile Link": "link", "Details of Red Flag": "flag", "Filters Applied": "filter", "Additional Details": "extra"}
    ] * 5
    )

    # Formatting
    adjust_column_and_row_sizes(ws1)
    adjust_column_and_row_sizes(ws2)

    wb.save("template.xlsx")
    print("[INFO] Workbook saved successfully for both Sheet1 & Sheet2.")
