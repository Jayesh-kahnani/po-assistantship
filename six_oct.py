from openpyxl import load_workbook

wb = load_workbook("TestJan26Courses.xlsx")
in_ws = wb["Input"]
out_ws = wb["Output"]
time_ws = wb.create_sheet("timetable")

HEADER_ROW = 1

# slots
slots = []

for i in range(20):
    slots.append(i+1)
# print(slots)

#finding columns with the keywords like title , instructor, etc

def find_column_index_by_keywords(sheet, header_row, keywords):
    for cell in sheet[header_row]:
        if cell.value is None:
            continue
        text = str(cell.value).lower().strip()
        if all(k.lower() in text for k in keywords):  # lowercase both sides
            return cell.col_idx   
    return None

instructor_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["Instructors"])
title_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["Course", "Title"])
type_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["Course", "Type"])
group_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["Group"])
required_slots_col = find_column_index_by_keywords(in_ws, HEADER_ROW, ["Required", "Slots"])
# print(instructor_col)


#replacing slots with instructors upon input

for r in range(HEADER_ROW + 1, in_ws.max_row + 1):
    current_instructor = str(in_ws.cell(row=r, column=instructor_col).value).strip()
    current_title = str(in_ws.cell(row=r, column=title_col).value).strip()
    current_type = str(in_ws.cell(row=r, column=type_col).value).strip()
    current_group = str(in_ws.cell(row=r, column=group_col).value).strip()
    current_required_slots = str(in_ws.cell(row=r, column=required_slots_col).value).strip()
   
    print(
    f"Instructor: {current_instructor}\n"
    f"Title: {current_title}\n"
    f"Type: {current_type}\n"
    f"Group: {current_group}\n"
    f"Required Slots: {current_required_slots}")
  
    if not current_instructor or not current_required_slots or not current_title or not current_type or not current_group:
        continue
    print("\n")
    slot_selection = input(f"Enter slots for {current_instructor} (comma-separated): ")

    
    selected_slots = [
        int(s.strip()) for s in slot_selection.split(",") if s.strip().isdigit() and int(s.strip()) in slots
    ]
    print("successfully added")

    # print("updated slots: ",selected_slots)
    for i in selected_slots:
        slots[i-1] = current_instructor
    # print(slots)
    print("\n" + "-"*40 + "\n")



# filling the new slots in sheets 

headers = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"]
time_ws.append(headers)  

rows = 4
cols = 5
slots_final= [] 

for row_num in range(1, rows + 1):
    current_row = []

    for col_num in range(1, cols + 1):
        index = (col_num - 1) * rows + (row_num - 1) 
        if index < len(slots):
            current_row.append(slots[index])

    time_ws.append(current_row)
    slots_final.append(current_row)

wb.save("timetable.xlsx")

