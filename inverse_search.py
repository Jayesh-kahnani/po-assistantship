from openpyxl import load_workbook

wb = load_workbook("functions.xlsx")
in_ws = wb["Sheet1"]
out_ws = wb["Sheet2"]

HEADER_ROW = 1
people = [] 
roles = []

def get_last_data_row(ws):
    for row in range(ws.max_row, 0, -1):
        if any(cell.value not in (None, "") for cell in ws[row]):
            return row
    return 0

last_row = get_last_data_row(in_ws)
# print(f"Last data row: {last_row}")

def find_column_index_by_keywords(sheet, header_row, keywords):
    for cell in sheet[header_row]:
        if cell.value is None:
            continue
        text = str(cell.value).lower()
        if all(k in text for k in keywords):
            return cell.col_idx   
    return None

people_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["people"])
resp_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["responsibilities"])

# for r in range(HEADER_ROW + 1, last_row + 1):
#     cell_value = in_ws.cell(row=r, column=people_col).value
#     if not cell_value:
#         continue

#     names = [name.strip() for name in str(cell_value).split(",") if name.strip()]

#     people.extend(names)

# print(f"Extracted people: {people}")

person_to_resp = {}


for r in range(HEADER_ROW + 1, last_row + 1):
    resp = in_ws.cell(row=r, column=resp_col).value
    people_cell = in_ws.cell(row=r, column=people_col).value
    
    if not people_cell or not resp:
        continue

    names = [n.strip() for n in str(people_cell).split(",") if n.strip()]
    for name in names:
        person_to_resp[name] = [str(s).strip() for s in person_to_resp[name] if s and str(s).strip()]
        person_to_resp[name] = list(set(person_to_resp[name]))  # Remove duplicates
        print(person_to_resp)

# for c in range(resp_col+1, last_row + 1):
#     for r in range(HEADER_ROW + 1, last_row + 1):
#         unit_cell = in_ws.cell(row=r, column=c).value

#         if not unit_cell:
#             continue
#     person_to_resp.setdefault(unit_cell, []).append(in_ws.cell(row=r, column=resp_col).value)

print(f"Person to Responsibilities mapping: {person_to_resp}")
out_ws.cell(row=1, column=1, value="People")
out_ws.cell(row=1, column=2, value="Responsibilities")

for i, (person, resp) in enumerate(person_to_resp.items(), start=2):
    out_ws.cell(row=i, column=1, value=person)
    out_ws.cell(row=i, column=2, value=", ".join(resp))
wb.save("functions_inverted1.xlsx")


