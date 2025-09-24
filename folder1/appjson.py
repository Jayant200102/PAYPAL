import unicodedata
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font

#  NORMALIZATION 
ZWS = "".join(["\u200b", "\u200c", "\u200d", "\ufeff"])  
TRANS = str.maketrans("", "", ZWS + "\u00ad")            

def norm(s: str) -> str:
    """Normalize strings for reliable header/key matching."""
    if s is None:
        return ""
    s = str(s)
    s = unicodedata.normalize("NFKC", s)
    s = s.replace("\xa0", " ")  
    s = s.translate(TRANS)
    s = " ".join(s.split())  
    return s.strip(" :\t\r\n-—").lower()

#  HELPERS 
def find_header_row(ws, expected_headers):
    """Find the row number where all expected headers exist."""
    expected = [norm(h) for h in expected_headers]
    for r in range(1, ws.max_row + 1):
        row_values = [norm(c.value) for c in ws[r] if c.value]
        if all(h in row_values for h in expected):
            return r
    raise ValueError(f"Header row with {expected_headers} not found in {ws.title}")

def write_single_column(ws, label_text, value, case_id=None):
    """Insert a new row below the label and write the value there.
       Special handling for Narrative with case_id.
    """
    target = norm(label_text)
    for r in range(1, ws.max_row + 1):
        if norm(ws.cell(row=r, column=1).value) == target:
            insert_at = r + 1
            ws.insert_rows(insert_at)  # push everything down

            if case_id and "narrative for casefile" in target:
                ws.cell(row=r, column=1).value = f"Narrative For Casefile {case_id}"
                ws.cell(row=r, column=1).font = Font(bold=True)
                ws.cell(row=r, column=1).alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )

            ws.cell(row=insert_at, column=1, value=value).alignment = Alignment(
                wrap_text=True, vertical="top"
            )
            return True
    print(f"[WARNING] Label '{label_text}' not found in sheet '{ws.title}'")
    return False

def write_table(ws, header_row, data):
    """Insert rows below header and write table data row-by-row."""
    headers = [norm(c.value) for c in ws[header_row] if c.value]
    col_index_map = {h: i + 1 for i, h in enumerate(headers)}

    rows_needed = len(data)
    ws.insert_rows(header_row + 1, rows_needed)  # insert enough rows

    for r_idx, row_data in enumerate(data, start=1):
        for col_name, value in row_data.items():
            key = norm(col_name)
            if key in col_index_map:
                col_idx = col_index_map[key]
                cell = ws.cell(row=header_row + r_idx, column=col_idx, value=value)
                cell.alignment = Alignment(wrap_text=True, vertical="top")

def adjust_column_and_row_sizes(ws):
    """Auto adjust column widths and row heights for readability."""
    col_widths = {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value:
                txt = str(cell.value)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
                col_widths[cell.column] = max(col_widths.get(cell.column, 0), len(txt))

    # adjust column widths
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(12, width * 1.2), 80)

    # adjust row heights
    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            if cell.value:
                txt = str(cell.value)
                col_w = ws.column_dimensions[get_column_letter(cell.column)].width or 10
                est_lines = (len(txt) // int(col_w)) + 1
                max_lines = max(max_lines, est_lines)
        ws.row_dimensions[row[0].row].height = max(15, max_lines * 15)

# MAIN 
if __name__ == "__main__":
    wb = openpyxl.load_workbook("template.xlsx")

    # Sheet1 
    ws1 = wb["Sheet1"]
    case_id = "SARPPUS_03461347"

    # Narrative text
    narrative = (
        "Based on the analysis of customer John Smith's transaction patterns, "
        "several suspicious activities have been identified that warrant further investigation "
        "and potential SAR filing.\n\n"
        "The customer exhibited unusual transaction behavior between December 1-15, 2024, "
        "with multiple high-value wire transfers totaling $127,000 occurring exclusively during non-business hours. "
        "This pattern deviates significantly from the customer's historical transaction profile.\n\n"
        "Key findings include:\n"
        "1. Structuring pattern: Five transactions of $9,999 each, just below the $10,000 reporting threshold\n"
        "2. Rapid fund movement: Deposits followed by immediate wire transfers within 24-48 hours\n"
        "3. Geographic anomalies: Transfers to jurisdictions with limited business justification\n"
        "4. Shell company indicators: Beneficiary entities lack substantive business operations\n\n"
        "The customer's risk profile has elevated from Medium to High based on these behavioral patterns. "
        "Additional due diligence revealed limited documentation supporting the stated business purpose of the transactions.\n\n"
        "Recommendation: Proceed with SAR filing based on suspicious transaction patterns and structuring indicators."
    )
    aml =(
            "AML-2105 : Elder Financial Exploitation typology."
    )

    additional_data = (
        "Total funds received from elderly customers."
    )

    # Single-column fields
    write_single_column(ws1, "AML Rule Information",aml )
    write_single_column(ws1, "Additional Data", additional_data)
    write_single_column(ws1, f"Narrative For Casefile {case_id}", narrative, case_id=case_id)

    # Red Flags (auto header detection)
    redflag_headers = ["Red Flag Name", "Severity"]
    redflag_header_row = find_header_row(ws1, redflag_headers)

    red_flags = [
        {"Red Flag Name": "Structuring - Just Below Reporting Threshold", "Severity": "High", },
        {"Red Flag Name": "Unusual Transaction Timing", "Severity": "High"},
        {"Red Flag Name": "Rapid Account Turnover", "Severity": "Medium"},
        {"Red Flag Name": "Geographic Risk Indicators", "Severity": "Medium"},
        {"Red Flag Name": "Shell Company Characteristics", "Severity": "High"}
    ]

    write_table(ws1, redflag_header_row, red_flags)

    # ----- Sheet2 -----
    ws2 = wb["Sheet2"]

    evidence_headers = ["Evidence Number","Type","Description of Red Flag Type","Associated Persons",
                        "Details of Red Flag","Filters Applied","Additional Details 2","Summary","Visualisation"]
    evidence_header_row = find_header_row(ws2, evidence_headers)

    evidence = [
        {"Evidence Number": 1, "Type": "A", "Description of Red Flag Type": "Doc A", "Associated Persons": "John Doe",
          "Details of Red Flag": "flag1", "Filters Applied": "filter1", "Additional Details 2": "extra1", "Summary": "This is the required summary", "Visualisation": ""},
        {"Evidence Number": 1, "Type": "A", "Description of Red Flag Type": "Doc A", "Associated Persons": "John Doe",
          "Details of Red Flag": "flag1", "Filters Applied": "filter1", "Additional Details 2": "extra1", "Summary": "This is the required summary", "Visualisation": ""}
    ]

    write_table(ws2, evidence_header_row, evidence)

    # Formatting
    adjust_column_and_row_sizes(ws1)
    adjust_column_and_row_sizes(ws2)

    wb.save("template.xlsx")
    print("[INFO] Workbook saved successfully for both Sheet1 & Sheet2.")
