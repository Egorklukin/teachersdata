from openpyxl import load_workbook
from openpyxl.styles import fills

class PatchedPatternFill(fills.PatternFill):
    def __init__(self, *args, **kwargs):
        kwargs.pop("extLst", None)
        super().__init__(*args, **kwargs)

fills.PatternFill = PatchedPatternFill

file_path = "Изменения.xlsx"
wb = load_workbook(file_path, data_only=True)

DAY_SHORT = {"пн": "Понедельник", "вт": "Вторник", "ср": "Среда",
             "чт": "Четверг", "пт": "Пятница", "сб": "Суббота"}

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

def is_yellow(cell):
    fill = cell.fill
    if fill is None or fill.fill_type != "solid":
        return False
    rgb = getattr(fill.start_color, "rgb", None)
    if isinstance(rgb, str) and rgb.upper().endswith("FFFF00"):
        return True
    idx = getattr(fill.start_color, "indexed", None)
    if idx in (5, 13):  # жёлтые индексированные цвета Excel
        return True
    return False

def class_name_at(ws, row, col):
    direct = clean(ws.cell(row, col).value)
    if direct:
        return direct
    for mr in ws.merged_cells.ranges:
        if mr.min_row <= row <= mr.max_row and mr.min_col <= col <= mr.max_col:
            return clean(ws.cell(mr.min_row, mr.min_col).value)
    return ""

# 1. Блоки дней: вертикально объединённые метки Пн/Вт/... в любой колонке
def find_day_blocks(ws):
    blocks = []
    for mr in ws.merged_cells.ranges:
        if mr.min_col == mr.max_col and mr.min_row != mr.max_row:
            val = clean(ws.cell(mr.min_row, mr.min_col).value).lower()
            for short, full in DAY_SHORT.items():
                if val.startswith(short):
                    blocks.append((mr.min_col, mr.min_row, mr.max_row, full))
                    break
    blocks.sort(key=lambda b: (b[1], b[0]))
    return blocks

# 2. Классы блока: пары колонок "Предмет | Каб." от метки дня вправо,
#    пока подряд встречается слово "Предмет" (так отсекаем соседние таблицы)
def find_classes(ws, label_col, r1):
    predmet_row = None
    for r in range(r1 - 1, max(r1 - 6, 0), -1):
        if any(clean(ws.cell(r, c).value).lower() == "предмет"
               for c in range(label_col + 2, ws.max_column + 1)):
            predmet_row = r
            break
    if predmet_row is None:
        return []
    class_row = predmet_row - 1

    classes = []
    c = label_col + 2
    while c <= ws.max_column and clean(ws.cell(predmet_row, c).value).lower() != "предмет":
        c += 1
    while c <= ws.max_column and clean(ws.cell(predmet_row, c).value).lower() == "предмет":
        name = class_name_at(ws, class_row, c)
        if name:
            classes.append((c, c + 1, name))
        c += 2
    return classes

# 3. Слоты урока: число в колонке "#" — начало слота, высота 2 строки
def find_slots(ws, number_col, r1, r2):
    starts = [r for r in range(r1, r2 + 1) if is_number(ws.cell(r, number_col).value)]
    slots = []
    for i, r in enumerate(starts):
        next_r = starts[i + 1] if i + 1 < len(starts) else r2 + 1
        height = None
        for mr in ws.merged_cells.ranges:
            if mr.min_col == number_col == mr.max_col and mr.min_row == r:
                height = mr.max_row - mr.min_row + 1
                break
        if height is None:
            height = min(next_r - r, 2)
        slots.append((r, min(r + height - 1, r2)))
    return slots[:9]

# 4. Формат слота: предметы и кабинеты через "/", "(изм.)" при жёлтой заливке
def format_slot(rows_data):
    if not rows_data:
        return "—", False
    lesson_changed = any(ly for (_, _, ly, _) in rows_data)
    room_changed = any(ry for (_, _, _, ry) in rows_data)

    lessons = list(dict.fromkeys(l for l, _, _, _ in rows_data if l))
    rooms = list(dict.fromkeys(r for _, r, _, _ in rows_data if r))

    lessons_str = "/".join(lessons)
    rooms_str = "/".join(rooms)

    if lesson_changed and lessons_str:
        lessons_str += "(изм.)"
    if room_changed and rooms_str:
        rooms_str += "(изм.)"

    if lessons_str and rooms_str:
        return f"{lessons_str} — каб. {rooms_str}", True
    return (lessons_str or rooms_str or "—"), lesson_changed or room_changed

# 5. Обход листа с изменениями
if "Изменения" not in wb.sheetnames:
    print("Лист 'Изменения' не найден. Листы в файле:", wb.sheetnames)
    raise SystemExit

change_sheets = ["Изменения"]

all_classes = {}  # имя класса -> {"class", "data"}

for sheet_name in change_sheets:
    ws = wb[sheet_name]

    for label_col, r1, r2, day in find_day_blocks(ws):
        classes = find_classes(ws, label_col, r1)
        slots = find_slots(ws, label_col + 1, r1, r2)

        for lesson_col, room_col, cname in classes:
            entry = all_classes.setdefault(cname, {"class": cname, "data": []})
            if any(d["day"] == day for d in entry["data"]):
                continue  # этот день уже собрали

            day_data = []
            for number, (s1, s2) in enumerate(slots, start=1):
                rows_data = []
                for r in range(s1, s2 + 1):
                    lcell = ws.cell(r, lesson_col)
                    rcell = ws.cell(r, room_col)
                    l_val = clean(lcell.value)
                    r_val = clean(rcell.value)
                    if l_val or r_val:
                        rows_data.append((l_val, r_val, is_yellow(lcell), is_yellow(rcell)))

                display, changed = format_slot(rows_data)
                day_data.append({"number": number, "display": display, "changed": changed})

            entry["data"].append({"day": day, "day_data": day_data})

all_classes = list(all_classes.values())

# 6. Вывод
print(f"Классов с изменениями: {len(all_classes)}")
for cls in all_classes:
    print(f"\nКласс: {cls['class']}")
    for day in cls["data"]:
        print(f"\n{day['day']}: {len(day['day_data'])} уроков")
        for l in day["day_data"]:
            print(f"    {l['number']}. {l['display']}")
