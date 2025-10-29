from openpyxl import load_workbook

wb = load_workbook("functions.xlsx")
in_ws = wb["Sheet1"]

out_ws = wb.create_sheet("Output")
HEADER_ROW = 1

def get_last_data_row(ws):
    for row in range(ws.max_row, 0, -1):
        if any(cell.value not in (None, "") for cell in ws[row]):
            return row
    return 0

last_row = get_last_data_row(in_ws)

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
unit_cols = [find_column_index_by_keywords(in_ws, HEADER_ROW, [f"unit{i}"]) for i in range(1, 4)]
unit_cols = [c for c in unit_cols if c]
# print(unit_cols)

# for r in range(HEADER_ROW + 1, last_row + 1):
#     cell_value = in_ws.cell(row=r, column=people_col).value
#     if not cell_value:
#         continue

#     names = [name.strip() for name in str(cell_value).split(",") if name.strip()]

#     people.extend(names)

# print(f"Extracted people: {people}")

person_data = {}

for r in range(HEADER_ROW + 1, last_row + 1):
    resp = in_ws.cell(row=r, column=resp_col).value
    if not resp:
        continue

    people_cell = in_ws.cell(row=r, column=people_col).value
    if not people_cell:
        continue
    people = [p.strip() for p in str(people_cell).split(",") if p.strip()]

    for idx, uc in enumerate(unit_cols, start=1):
        name = in_ws.cell(row=r, column=uc).value
        if name:
            name = name.strip()
            if name not in person_data:
                person_data[name] = {"responsibilities": set(), "units": set()}
            person_data[name]["responsibilities"].add(resp)
            person_data[name]["units"].add(f"Unit{idx}")

# for c in range(resp_col+1, last_row + 1):
#     for r in range(HEADER_ROW + 1, last_row + 1):
#         unit_cell = in_ws.cell(row=r, column=c).value

#         if not unit_cell:
#             continue
#     person_to_resp.setdefault(unit_cell, []).append(in_ws.cell(row=r, column=resp_col).value)


out_ws.cell(row=1, column=1, value="People")
out_ws.cell(row=1, column=2, value="Responsibilities")
out_ws.cell(row=1, column=3, value="Units")

for i, (person, data) in enumerate(sorted(person_data.items()), start=2):
    out_ws.cell(row=i, column=1, value=person)
    out_ws.cell(row=i, column=2, value=", ".join(sorted(data["responsibilities"])))
    out_ws.cell(row=i, column=3, value=", ".join(sorted(data["units"])))

wb.save("functions_inverted_final.xlsx")
