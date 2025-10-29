from openpyxl import load_workbook

wb = load_workbook("root.xlsx")
in_ws = wb["Sheet1"]
out_ws = wb.create_sheet("Search Results")
HEADER_ROW = 1

where_to_find = input(" what do you want to find? (in this case, should be among- 'region', 'rep', 'item' ) ").strip().lower()

def find_column_index_by_keywords(sheet, row_index, keywords):
    for cell in sheet[row_index]:
        if cell.value is None:
            continue
        text = str(cell.value).lower().strip()
        if all(k.lower() in text for k in keywords):  # lowercase both sides
            return cell.col_idx   
    return None


def find_rows_by_keywords(sheet, col_index, keywords):
    matches = []
    for row in range(1, sheet.max_row + 1):
        cell = sheet.cell(row=row, column=col_index)
        if not cell.value:
            continue
        text = str(cell.value).lower().strip()
        if all(k.lower() in text for k in keywords):
            matches.append(row)
    return matches if matches else None

where_to_find_col = find_column_index_by_keywords(in_ws, HEADER_ROW, [where_to_find])

# find the header colums for everything 
item_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["item"])
rep_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["rep"])
region_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["region"])
units_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["units"])
unit_cost_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["unitcost"])
row_total_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["total"])
order_date_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["orderdate"])

# if where_to_find_col has typo
if not where_to_find_col:
    exit(f"Column for '{where_to_find}' not found. Please rerun.")

what_to_find = input(f" Enter the {where_to_find} you want to search for: ").strip().lower()

# row search
what_row = find_rows_by_keywords(in_ws, where_to_find_col, [what_to_find])

if not what_row:
    exit(f"No rows found for '{what_to_find}' in column '{where_to_find}'. Please rerun.")


final_total = 0
print("-----------------------------------------------------")

# print(what_row)
for row in what_row:
    item = in_ws.cell(row=row, column=item_col).value
    unit = in_ws.cell(row=row, column=units_col).value
    rep = in_ws.cell(row=row, column=rep_col).value
    region = in_ws.cell(row=row, column=region_col).value
    unit_cost = float(in_ws.cell(row=row, column=unit_cost_col).value)
    row_total = float(in_ws.cell(row=row, column=row_total_col).value)
    print("region: ", region, " | ", "rep: ", rep, " | ", "item: ", item, " | ", "units: ", unit, " | ", "unitcost: ", unit_cost, " | ", "total: ", row_total)
    print("-----------------------------------------------------")
    final_total += row_total


print("final_total: ", round(final_total, 2))
print("-----------------------------------------------------")
