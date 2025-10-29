from openpyxl import load_workbook

# --- Load workbook and sheets ---
wb = load_workbook("TestJan26Courses.xlsx")
timetable_ws = wb["Sheet1"]  # timetable sheet
courses_ws = wb["Sheet2"]    # course allocations sheet

# --- Configuration ---
slot_2 = 2  # 10:45-12:45
slot_3 = 3  # 01:00-03:00
days = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]  # adjust as needed
course_type_col = 3  # 'Course Type' column in Sheet2
cohorts_col = 4      # 'Cohorts' column in Sheet2
allocation_col = 5   # 'Allocation' column in Sheet2
no_lunch_col = 6     # 'no lunch?' column in Sheet2

header_row = 1  # row with headers

# --- Step 1: Build timetable mapping from Sheet1 ---
# Structure: timetable[day][slot] = list of group keywords
timetable = {day: {} for day in days}

for r in range(header_row + 1, timetable_ws.max_row + 1):
    slot_num_cell = timetable_ws.cell(row=r, column=1).value
    if slot_num_cell is None:
        continue
    # iterate over days
    for c, day in enumerate(days, start=3):  # day columns start from col 3
        cell_val = timetable_ws.cell(row=r, column=c).value
        if cell_val is None:
            continue
        # clean group names: ignore numbers in parentheses, convert to lowercase
        groups = []
        for g in str(cell_val).split("/"):
            g_clean = g.split("(")[0].strip().lower()
            if g_clean:
                groups.append(g_clean)
        timetable[day][int(slot_num_cell)] = groups

# --- Step 2: Check each course/cohort for lunch conflicts ---
for r in range(header_row + 1, courses_ws.max_row + 1):
    allocation_cell = courses_ws.cell(row=r, column=allocation_col).value
    course_type_cell = courses_ws.cell(row=r, column=course_type_col).value
    cohorts_cell = courses_ws.cell(row=r, column=cohorts_col).value

    if not allocation_cell or not cohorts_cell:
        continue

    # Convert course type to lowercase for keyword detection
    course_type = str(course_type_cell).lower()
    is_major = "major" in course_type
    is_minor = "minor" in course_type

    # Build per-day cohort slots
    cohort_slots_per_day = {day: [] for day in days}
    for alloc in allocation_cell.split(","):
        alloc = alloc.strip()
        if len(alloc) < 4:
            continue
        day_str = alloc[:3]  # e.g., 'Mon'
        slot_num = int(alloc[3:])
        if day_str in cohort_slots_per_day:
            cohort_slots_per_day[day_str].append(slot_num)

    # Check if cohort has both slot 2 and slot 3 → misses lunch
    missed_lunch = False
    for day, slots_list in cohort_slots_per_day.items():
        if slot_2 in slots_list and slot_3 in slots_list:
            missed_lunch = True
            break

    # Write result to 'no lunch?' column
    courses_ws.cell(row=r, column=no_lunch_col).value = missed_lunch

# --- Save workbook ---
wb.save("YourWorkbook_no_lunch_filled.xlsx")
print("Done — 'no lunch?' column updated.")
