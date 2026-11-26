from openpyxl import load_workbook
from openpyxl.styles import fills

class PatchedPatternFill(fills.PatternFill):
    def __init__(self, *args, **kwargs):
        kwargs.pop("extLst", None)
        super().__init__(*args, **kwargs)

fills.PatternFill = PatchedPatternFill

file_path = "Raspisanie.xlsx"
wb = load_workbook(file_path, data_only=True)
students_list = wb["Расписание"]

DAY_SHORT = {"Пн": "Понедельник", "Вт": "Вторник", "Ср": "Среда",
             "Чт": "Четверг", "Пт": "Пятница", "Сб": "Суббота"}
NAME_ROW = 5
NUMBER_COL = 2      # колонка B — номер урока
LESSONS_PER_DAY = 9

def clean(value):
    if value is None:
        return ""
    value = str(value).strip()
    if value in ("-", "–", "—", "−"):
        return ""
    return value

def is_number(value):
    if value is None:
        return False
    try:
        float(str(value).strip())
        return True
    except (ValueError, TypeError):
        return False

# 1. Блоки классов: объединённые ячейки в строке 5
blocks = []
for mr in students_list.merged_cells.ranges:
    if mr.min_row == NAME_ROW == mr.max_row and (mr.max_col - mr.min_col + 1) >= 2:
        name = students_list.cell(row=NAME_ROW, column=mr.min_col).value
        if name and str(name).strip():
            blocks.append((mr.min_col, str(name).strip()))
blocks.sort()

# 2. Строки-заголовки дней в колонке A
day_rows = []
for row in range(NAME_ROW + 1, students_list.max_row + 1):
    val = clean(students_list.cell(row, 1).value)
    for short, full in DAY_SHORT.items():
        if short.lower() in val.lower():
            day_rows.append((row, full))
            break
day_rows.sort()

# 3. Слоты уроков: число в колонке B — начало слота, слот не длиннее 2 строк
def find_slots(day_start, day_end):
    starts = [r for r in range(day_start, day_end + 1)
              if is_number(students_list.cell(r, NUMBER_COL).value)]
    slots = []
    for i, r in enumerate(starts):
        next_r = starts[i + 1] if i + 1 < len(starts) else day_end + 1
        slot_end = min(next_r - 1, r + 1)
        slots.append((r, slot_end))
    return slots[:LESSONS_PER_DAY]

# 4. Сбор расписания
all_classes = []

for class_col, class_name in blocks:
    lesson_col = class_col
    room_col = class_col + 1

    class_schedule = {"class": class_name, "data": []}

    for i, (label_row, day_name) in enumerate(day_rows):
        day_end = day_rows[i + 1][0] - 1 if i + 1 < len(day_rows) else students_list.max_row

        day_data = []
        for number, (r1, r2) in enumerate(find_slots(label_row, day_end), start=1):
            lessons_in_slot = []
            rooms_in_slot = []

            for r in range(r1, r2 + 1):
                l_val = clean(students_list.cell(r, lesson_col).value)
                r_val = clean(students_list.cell(r, room_col).value)
                if l_val or r_val:
                    lessons_in_slot.append(l_val)
                    rooms_in_slot.append(r_val)

            if not lessons_in_slot:
                formatted_line = "—"
            else:
                # Убираем дубликаты предметов, сохраняя порядок (Физра Фз2/Фз1 -> один предмет)
                unique_lessons = []
                seen = set()
                for l in lessons_in_slot:
                    if l and l not in seen:
                        unique_lessons.append(l)
                        seen.add(l)
                lessons_str = "/".join(unique_lessons)
                rooms_str = "/".join(rooms_in_slot)

                if rooms_str:
                    formatted_line = f"{lessons_str} — каб. {rooms_str}"
                else:
                    formatted_line = lessons_str

            day_data.append({
                "number": number,
                "display": formatted_line,
            })

        class_schedule["data"].append({"day": day_name, "day_data": day_data})

    all_classes.append(class_schedule)

# 5. Вывод
print(f"Найдено классов: {len(all_classes)}\n")
for cls in all_classes:
    print(f"Класс: {cls['class']}")
    for day in cls["data"]:
        print(f"\n{day['day']}: {len(day['day_data'])} уроков")
        for l in day["day_data"]:
            print(f"    {l['number']}. {l['display']}")
