import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment
from copy import copy

def build_table_mapping(wb, table_defs):
    table_mapping = {}
    for table_name, columns in table_defs.items():
        for ws in wb.worksheets:
            header_row = detect_table_headers(ws, columns)
            if header_row:
                start_col = find_start_col(ws, columns, header_row)
                num_dummy_rows = count_dummy_rows(ws, header_row)
                table_mapping[table_name] = {
                    "sheet": ws,
                    "header_row": header_row,
                    "start_col": start_col,
                    "num_dummy_rows": num_dummy_rows,
                    "columns": columns
                }
                break
    return table_mapping


def detect_table_headers(ws, columns):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        row_values = [str(cell.value).strip() if cell.value else "" for cell in row]
        if all(col in row_values for col in columns):
            return row[0].row
    return None


def find_start_col(ws, columns, header_row):
    row = ws[header_row]
    for idx, cell in enumerate(row, start=1):
        if cell.value in columns:
            return idx
    return 1


def count_dummy_rows(ws, header_row):
    count = 0
    row_idx = header_row + 1
    while row_idx <= ws.max_row:
        if all(ws.cell(row=row_idx, column=c).value is None for c in range(1, ws.max_column+1)):
            break
        count += 1
        row_idx += 1
    return count


def write_table_data(table_mapping, table_name, data):
    mapping = table_mapping[table_name]
    ws = mapping["sheet"]
    header_row = mapping["header_row"]
    columns = mapping["columns"]

    # map column names to Excel col index
    col_index_map = {}
    for col_idx, cell in enumerate(ws[header_row], start=1):
        if cell.value in columns:
            col_index_map[cell.value] = col_idx

    rows_needed = len(data)
    dummy_rows = mapping["num_dummy_rows"]
    diff = rows_needed - dummy_rows

    if diff > 0:
        ws.insert_rows(header_row + dummy_rows + 1, diff)
    elif diff < 0:
        ws.delete_rows(header_row + rows_needed + 1, -diff)

    # write data
    for r_idx, row_data in enumerate(data):
        for col_name, value in row_data.items():
            if col_name in col_index_map:
                ws.cell(
                    row=header_row + 1 + r_idx,
                    column=col_index_map[col_name],
                    value=value
                )

    mapping["num_dummy_rows"] = rows_needed



def adjust_column_and_row_sizes(ws):
    """
    Adjusts column widths and row heights in the given worksheet
    so that long text is wrapped and fully visible.
    """
    col_widths = {}

    # Loop through all cells to calculate column widths and apply wrap text
    for row in ws.iter_rows():
        for cell in row:
            if cell.value:
                value = str(cell.value)

                # Wrap text inside the cell
                cell.alignment = Alignment(wrap_text=True, vertical="top")

                # Track max width needed for this column
                col_widths[cell.column] = max(col_widths.get(cell.column, 0), len(value))

    # Adjust column widths
    for col_idx, width in col_widths.items():
        col_letter = get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = min(width * 1.2, 100)  # cap at 100

    # Adjust row heights dynamically based on estimated line count
    for row in ws.iter_rows():
        max_lines = 1
        for cell in row:
            if cell.value:
                value = str(cell.value)
                col_width = ws.column_dimensions[get_column_letter(cell.column)].width or 10
                est_lines = (len(value) // int(col_width)) + 1
                max_lines = max(max_lines, est_lines)
        ws.row_dimensions[row[0].row].height = max_lines * 15  # ~15px per line



if __name__ == "__main__":
    wb = openpyxl.load_workbook("template.xlsx")

    table_defs = {
        "Expenses": ["Citations"],
        "Sales": ["Narrative For Casefile"],
        "Evidence": ["Evidence Number","Type","Description", "Associated Person","Casefile Link",
                     "Details of Red Flag", "Filters Applied", "Additional Details"],
    }

    table_mapping = build_table_mapping(wb, table_defs)

    sales_data = [
        {"Narrative For Casefile": ' On reviewing the submitted documents, it was noted that several transactions were routed through multiple intermediary accounts before reaching the final beneficiary. This pattern, combined with the unusually high frequency of transfers within a short time span, raises potential red flags for layering activity consistent with money laundering typologies. Furthermore, interviews with associated persons revealed inconsistencies in their explanations regarding the origin of funds. The absence of proper supporting invoices, mismatched dates across contractual agreements, and repetitive usage of similar vendor names point toward deliberate structuring of records. It is recommended that enhanced due diligence measures be initiated, including verification of counterparties, forensic review of electronic communications, and reconciliation of financial statements with declared business activities. If irregularities persist, escalation to regulatory authorities under applicable anti-financial crime legislation may be required'},
    ]
    expenses_data = [
        {
            "Citations": "Last Last Last weekend’s beach party felt like stepping into a postcard. We arrived just before sunset, when the sky started painting itself in bands of tangerine and violet. Someone had set up string lights between palm trees, and a small speaker spilled easygoing beats over the sand. I wandered barefoot to the shoreline, letting cool water lap my ankles, then joined a circle tossing a frisbee that kept skimming the foam. The grill hissed, the ice chest clicked open and shut, and laughter kept drifting like gulls. I tried a pineapple mocktail with too many umbrellas and learned a clumsy two-step from a stranger. Later, we built a low fire and passed around stories, each one taller than the last. A couple of friends waded out with glow sticks, leaving green comets behind their wrists. When the moon cleared the clouds, the ocean turned to liquid aluminum and everyone went quiet for a minute. Sand stuck to everything—cups, towels, hair—but nobody cared. I left with salty skin, a phone full of blurry photos, and that pleasant tiredness you only get from wind, sun, and dancing on uneven ground. On the ride home, waves still echoed softly in my head, all night..."
        }
    ]

    evidence_data = [
        {"Evidence Number":1,"Type":"A","Description":"ABCD", "Associated Person":"ABCD","Casefile Link":"ABCD",
         "Details of Red Flag":"ABCD", "Filters Applied":"ABCD", "Additional Details":"ABCD"}
    ] * 5  

    # Write data into tables
    write_table_data(table_mapping, "Sales", sales_data)
    write_table_data(table_mapping, "Expenses", expenses_data)
    write_table_data(table_mapping, "Evidence", evidence_data)

    # Adjust column/row sizes for each updated sheet
    adjust_column_and_row_sizes(table_mapping["Sales"]["sheet"])
    adjust_column_and_row_sizes(table_mapping["Expenses"]["sheet"])
    adjust_column_and_row_sizes(table_mapping["Evidence"]["sheet"])

    # Save workbook
    wb.save("template.xlsx")
