from openpyxl import load_workbook

wb = load_workbook("TestJan26Courses.xlsx")
in_ws = wb["Input"]
out_ws = wb["Output"]

HEADER_ROW = 1


#finding columns with the keywords like title , instructor, etc

def find_column_index_by_keywords(sheet, header_row, keywords):
    for cell in sheet[header_row]:
        if cell.value is None:
            continue
        text = str(cell.value).lower()
        if all(k in text for k in keywords):
            return cell.col_idx   
    return None


title_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["course", "title"])

type_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["type", "course"])


# where to put the value.. this is the next part that i have to work on 
if out_ws.max_row == 1 and out_ws.cell(row=1, column=1).value is None:
    out_row = 1
else:
    out_row = out_ws.max_row + 1


# 
copied_count = 0
for r in range(HEADER_ROW + 1, in_ws.max_row + 1):
    type_cell = in_ws.cell(row=r, column=type_col).value
    if type_cell is None:
        continue
    type_text = str(type_cell).strip().lower()
    

    if "major core" in type_text:
        title_value = in_ws.cell(row=r, column=title_col).value

        if isinstance(title_value, str):
            title_value = title_value.strip()
        out_ws.cell(row=out_row, column=1).value = title_value
        out_row += 1
        copied_count += 1


# --- Save to a new file (safer) ---
wb.save("TestJan26Courses_updated.xlsx")

print(f"Done — copied {copied_count} title(s) into 'TestJan26Courses_updated.xlsx', sheet 'Output'.")