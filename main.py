from openpyxl import load_workbook
from openpyxl.styles import fills

class PatchedPatternFill(fills.PatternFill):
    def __init__(self, *args, **kwargs):
        kwargs.pop("extLst", None)
        super().__init__(*args, **kwargs)

fills.PatternFill = PatchedPatternFill

file_path = "Raspisanie.xlsx"
wb = load_workbook(file_path, data_only=True)
teachers_list = wb["Учителя"]

DAYS = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]
START_COL = 2          # колонка B — «Предмет» понедельника (общая для всех учителей)
LESSONS_COUNT = 9

def clean(value):
    if value is None:
        return ""
    value = str(value).strip()
    return "" if value == "-" else value

# 1. Ищем строки с именами: объединённые ячейки в одной строке шириной от 12 колонок
#    (имя учителя объединено на весь блок B:M, а заголовки дней — только на 2 колонки)
blocks = []
for mr in teachers_list.merged_cells.ranges:
    if mr.min_row == mr.max_row and (mr.max_col - mr.min_col + 1) >= 12:
        name = teachers_list.cell(row=mr.min_row, column=mr.min_col).value
        if name and str(name).strip():
            blocks.append((mr.min_row, str(name).strip()))

blocks.sort()  # сверху вниз по строке имени

teachers_data = []

for name_row, name in blocks:
    # Ищем первую строку блока, где в колонке A стоит номер урока "1"
    first_lesson_row = next(
        r for r in range(name_row + 1, name_row + 10)
        if str(teachers_list.cell(row=r, column=1).value).strip() in ("1", "1.")
    )

    teacher = {"teacher": name, "data": []}

    for day_idx, day_name in enumerate(DAYS):
        lesson_col = START_COL + day_idx * 2
        room_col = lesson_col + 1

        day_data = []
        for number, row in enumerate(range(first_lesson_row, first_lesson_row + LESSONS_COUNT), start=1):
            day_data.append({
                "number": number,
                "lesson_and_class": clean(teachers_list.cell(row=row, column=lesson_col).value),
                "classroom": clean(teachers_list.cell(row=row, column=room_col).value),
            })
        teacher["data"].append({"day": day_name, "day_data": day_data})

    teachers_data.append(teacher)


# Вывод для проверки
print(f"Найдено учителей: {len(teachers_data)}")
for t in teachers_data:
    print(f"Учитель: {t['teacher']}")
    for day in t["data"]:
        print(f"  {day['day']}:")
        for lesson in day["day_data"]:
            if lesson["lesson_and_class"]:
                print(f"    {lesson['number']}. {lesson['lesson_and_class']} — каб. {lesson['classroom']}")
            else:
                print(f"    {lesson['number']}. —")