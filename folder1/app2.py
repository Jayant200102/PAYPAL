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

    # write data with text wrapping
    for r_idx, row_data in enumerate(data):
        for col_name, value in row_data.items():
            if col_name in col_index_map:
                cell = ws.cell(
                    row=header_row + 1 + r_idx,
                    column=col_index_map[col_name],
                    value=value
                )
                # Enable wrapping so long text stays inside the cell
                cell.alignment = Alignment(wrap_text=True)

    mapping["num_dummy_rows"] = rows_needed

    # auto adjust column widths
    for col_name, col_idx in col_index_map.items():
        max_length = 0
        for row in range(header_row, header_row + rows_needed + 1):
            cell_value = ws.cell(row=row, column=col_idx).value
            if cell_value:
                max_length = max(max_length, len(str(cell_value)))
        adjusted_width = min(max_length + 2, 100)  # cap to avoid huge width
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted_width


if __name__ == "__main__":
    wb = openpyxl.load_workbook("template.xlsx")

    table_defs = {
        "Expenses": ["Citations"],
        "Sales": ["Narrative For Casefile"],
        "Evidence": [
            "Evidence Number", "Type", "Description", "Associated Person",
            "Casefile Link", "Details of Red Flag", "Filters Applied", "Additional Details"
        ],
    }

    table_mapping = build_table_mapping(wb, table_defs)

    sales_data = [
        {"Narrative For Casefile": 'This is a very long narrative. It will automatically wrap inside the cell instead of overflowing into the next one.I have Python code that saves data into an Excel file in a predefined format. The issue I’m facing is that when the "narrative" field (in casefile data) contains a long text, the Excel cell does not resize automatically — the text gets cut off instead of adjusting. I need you to: Fix the code so that the Excel cell height/width changes dynamically to fit the full narrative text. Suggest the best approach (e.g., auto-fit row height, wrap text, adjust column width, or a combination) so that the text is always visible. Provide a working, production-ready code example with proper formatting, comments, and best practices. If there are multiple ways (using openpyxl, xlsxwriter, or pandas.ExcelWriter), explain which is most robust and why. Please make sure the final code dynamically adjusts the cell size whenever text is shortened or lengthened, without manual resizing. below is the python code'},
    ]

    expenses_data = [
        {
             "Citations": "Last weekend’s beach party felt like stepping into a postcard. We arrived just before sunset, when the sky started painting itself in bands of tangerine and violet. Someone had set up string lights between palm trees, and a small speaker spilled easygoing beats over the sand. I wandered barefoot to the shoreline, letting cool water lap my ankles, then joined a circle tossing a frisbee that kept skimming the foam. The grill hissed, the ice chest clicked open and shut, and laughter kept drifting like gulls. I tried a pineapple mocktail with too many umbrellas and learned a clumsy two-step from a stranger. Later, we built a low fire and passed around stories, each one taller than the last. A couple of friends waded out with glow sticks, leaving green comets behind their wrists. When the moon cleared the clouds, the ocean turned to liquid aluminum and everyone went quiet for a minute. Sand stuck to everything—cups, towels, hair—but nobody cared. I left with salty skin, a phone full of blurry photos, and that pleasant tiredness you only get from wind, sun, and dancing on uneven ground. On the ride home, waves still echoed softly in my head, all night.A sunflower always turns its face toward the sun, following its path across the sky.\n\nThe deepest point on Earth, the Mariana Trench, is over 36,000 feet below sea level.\n\nHoney never spoils; archaeologists have found edible honey in ancient Egyptian tombs.A sunflower always turns its face toward the sun, following its path across the sky.\n\nThe deepest point on Earth, the Mariana Trench, is over 36,000 feet below sea level.\n\nHoney never spoils; archaeologists have found edible honey in ancient Egyptian tombs.A sunflower always turns its face toward the sun, following its path across the sky.\n\nThe deepest point on Earth, the Mariana Trench, is over 36,000 feet below sea level.\n\nHoney never spoils; archaeologists have found edible honey in ancient Egyptian tombs."
        }
    ]

    evidence_data = [
        {"Evidence Number": 1, "Type": "A", "Description": "ABCD", "Associated Person": "ABCD",
         "Casefile Link": "ABCD", "Details of Red Flag": "ABCD", "Filters Applied": "ABCD", "Additional Details": "ABCD"}
    ] * 10  # repeat sample rows

    write_table_data(table_mapping, "Sales", sales_data)
    write_table_data(table_mapping, "Expenses", expenses_data)
    write_table_data(table_mapping, "Evidence", evidence_data)

    wb.save("template.xlsx")
