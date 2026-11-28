"""
Excel: шаблон для заполнения, импорт списков (классы, учителя, кабинеты, предметы, нагрузка)
и выгрузка расписания всей школы. Не зависит от Streamlit.
"""
from __future__ import annotations

import io
import math
import uuid

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

DAY_NAMES = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]

# Баллы трудности по умолчанию (ориентир; сверьте с Прил. 4 СП ҚР ДСМ-76)
DEFAULT_SUBJECTS = {
    "казахский язык": (8, None), "казахская литература": (6, None), "русский язык": (7, None),
    "русская литература": (5, None), "литературное чтение": (5, None), "английский язык": (8, "английский"),
    "математика": (10, None), "алгебра": (10, None), "геометрия": (11, None),
    "информатика": (7, "информатика"), "цифровая грамотность": (5, "информатика"),
    "естествознание": (7, None), "физика": (11, "физика"), "химия": (11, "химия"), "биология": (8, None),
    "география": (6, None), "история казахстана": (6, None), "всемирная история": (6, None),
    "основы права": (5, None), "физическая культура": (3, "спортзал"), "художественный труд": (3, "труд"),
    "музыка": (2, None), "нвп": (4, None), "глобальные компетенции": (4, None),
}

# --- структура шаблона: лист -> [(заголовок, поле, ширина)] ---
SHEETS = {
    "Классы": [("Класс", "name", 10), ("Параллель", "grade", 11), ("Смена", "shift", 8),
               ("Язык обучения", "language", 15), ("Учащихся", "students", 11),
               ("Подгрупп (1 = не делится)", "groups_count", 16), ("Домашний кабинет", "home_room", 18),
               ("Первый урок", "first_lesson", 12), ("Макс. уроков в день", "max_lessons_per_day", 14)],
    "Учителя": [("ФИО", "full_name", 36), ("Сокращение", "short", 16),
                ("Макс. уроков в день", "max_lessons_per_day", 14), ("Макс. окон в день", "max_gaps_per_day", 14),
                ("Цвет (HEX, необязательно)", "color", 14)],
    "Кабинеты": [("Кабинет", "name", 16), ("Тип", "room_type", 16), ("Мест", "capacity", 8)],
    "Предметы": [("Предмет", "name", 28), ("Сокращение", "short", 12), ("Балл трудности", "difficulty", 12),
                 ("Тип кабинета", "room_type", 16), ("Макс. в день", "max_per_day", 10),
                 ("Сдвоенный (да/нет)", "allow_double", 12)],
    "Нагрузка": [("Класс", "class", 10), ("Предмет", "subject", 28), ("Часов в неделю", "hours", 10),
                 ("Деление", "division", 13), ("Учитель (общий / 1 гр)", "t1", 30),
                 ("Учитель 2 гр", "t2", 30), ("Учитель 3 гр", "t3", 30), ("Кабинет (необязательно)", "room", 16)],
}
DIV_COMMON, DIV_SPLIT = "Общий", "Подгруппы"
ROOM_TYPES = ["общий", "информатика", "химия", "физика", "биология", "спортзал", "английский", "труд", "актовый зал"]

HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(bold=True, color="FFFFFF")
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _blank(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and not v.strip())


def _s(v):
    if _blank(v):
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _i(v, default=None):
    if _blank(v):
        return default
    try:
        return int(float(str(v).replace(",", ".")))
    except ValueError:
        return default


def _key(v):
    return (_s(v) or "").lower().replace("ё", "е")


def _yes(v):
    return _key(v) in ("да", "1", "true", "yes", "иә", "+", "истина")


# =================================================================== ШАБЛОН
def build_template(data: dict | None = None) -> bytes:
    """Шаблон Excel. Если передать data — листы будут заполнены текущими данными."""
    data = data or {}
    wb = Workbook()
    ins = wb.active
    ins.title = "Инструкция"
    lines = [
        ("Как заполнить шаблон", True),
        ("1. Заполните листы «Классы», «Учителя», «Кабинеты», «Предметы». Можно заполнить только нужные листы.", False),
        ("2. Классы: «Подгрупп» — на сколько групп делится класс (1 — не делится, 2 — две подгруппы).", False),
        ("3. Лист «Нагрузка»: одна строка = один предмет в одном классе.", False),
        ("   • Деление = «Общий» — урок для всего класса, укажите одного учителя в колонке «Учитель (общий / 1 гр)».", False),
        ("   • Деление = «Подгруппы» — класс делится: укажите учителя для КАЖДОЙ подгруппы (1 гр, 2 гр, 3 гр).", False),
        ("     Подгруппы идут одновременно в разных кабинетах, поэтому учителя должны быть разными.", False),
        ("4. Названия классов, предметов и учителей в «Нагрузке» выбирайте из выпадающего списка.", False),
        ("5. Если предмета нет на листе «Предметы», он будет создан автоматически с баллом трудности по умолчанию.", False),
        ("6. Сохраните файл и загрузите его в приложении: «Импорт / экспорт» → «Загрузить из Excel».", False),
        ("", False),
        ("Пример листа «Нагрузка»:", True),
        ("5А | Математика | 5 | Общий | Ахметова А.А. | | |", False),
        ("5А | Английский язык | 3 | Подгруппы | Сериков С.С. | Жумабаева Ж.Ж. | |", False),
        ("5А | Информатика | 1 | Подгруппы | Касымов К.К. | Нурланова Н.Н. | | ", False),
        ("", False),
        ("Типы кабинетов: " + ", ".join(ROOM_TYPES), False),
        ("Баллы трудности: ориентир — Приложение 4 СП «Санитарно-эпидемиологические требования к объектам образования».", False),
    ]
    for i, (txt, bold) in enumerate(lines, 1):
        c = ins.cell(row=i, column=1, value=txt)
        c.font = Font(bold=bold, size=13 if bold else 11)
    ins.column_dimensions["A"].width = 120

    rooms = {r["id"]: r["name"] for r in data.get("rooms", [])}
    cls_name = {c["id"]: c["name"] for c in data.get("classes", [])}
    subj_name = {s["id"]: s["name"] for s in data.get("subjects", [])}
    t_name = {t["id"]: t["full_name"] for t in data.get("teachers", [])}

    rows = {
        "Классы": [dict(c, home_room=rooms.get(c.get("home_room_id")), groups_count=c.get("groups_count") or 1)
                   for c in sorted(data.get("classes", []), key=lambda c: (c.get("grade") or 0, c["name"]))],
        "Учителя": sorted(data.get("teachers", []), key=lambda t: t["full_name"]),
        "Кабинеты": sorted(data.get("rooms", []), key=lambda r: r["name"]),
        "Предметы": [dict(s, allow_double="да" if s.get("allow_double") else "нет")
                     for s in sorted(data.get("subjects", []), key=lambda s: s["name"])],
        "Нагрузка": workloads_to_rows(data.get("workloads", []), cls_name, subj_name, t_name, rooms, data.get("classes", [])),
    }

    for title, cols in SHEETS.items():
        ws = wb.create_sheet(title)
        for j, (h, _, w) in enumerate(cols, 1):
            c = ws.cell(row=1, column=j, value=h)
            c.fill, c.font, c.border = HDR_FILL, HDR_FONT, BORDER
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ws.column_dimensions[get_column_letter(j)].width = w
        ws.row_dimensions[1].height = 32
        ws.freeze_panes = "A2"
        for i, r in enumerate(rows[title], 2):
            for j, (_, f, _) in enumerate(cols, 1):
                ws.cell(row=i, column=j, value=r.get(f))

    # выпадающие списки
    N = 1000
    def dv(ws, formula, col):
        v = DataValidation(type="list", formula1=formula, allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(v)
        v.add(f"{col}2:{col}{N}")
    wl = wb["Нагрузка"]
    dv(wl, "='Классы'!$A$2:$A$500", "A")
    dv(wl, "='Предметы'!$A$2:$A$500", "B")
    dv(wl, f'"{DIV_COMMON},{DIV_SPLIT}"', "D")
    for col in "EFG":
        dv(wl, "='Учителя'!$A$2:$A$500", col)
    dv(wl, "='Кабинеты'!$A$2:$A$500", "H")
    dv(wb["Классы"], '"1,2,3"', "F")
    dv(wb["Классы"], '"1,2"', "C")
    dv(wb["Классы"], '"каз,рус,англ"', "D")
    dv(wb["Классы"], "='Кабинеты'!$A$2:$A$500", "G")
    dv(wb["Кабинеты"], '"' + ",".join(ROOM_TYPES) + '"', "B")
    dv(wb["Предметы"], '"' + ",".join(ROOM_TYPES) + '"', "D")
    dv(wb["Предметы"], '"да,нет"', "F")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def workloads_to_rows(workloads, cls_name, subj_name, t_name, rooms, classes):
    """Нагрузка из БД -> строки листа (подгруппы одного предмета сворачиваются в одну строку)."""
    groups, out = {}, []
    for w in workloads:
        if w.get("split_key"):
            groups.setdefault((w["class_id"], w["split_key"]), []).append(w)
        else:
            out.append(dict(class_=w["class_id"], subject=subj_name.get(w["subject_id"]), hours=w["hours_per_week"],
                            division=DIV_COMMON, t1=t_name.get(w["teacher_id"]), room=rooms.get(w.get("room_id"))))
    for (cid, _), ws in groups.items():
        ws = sorted(ws, key=lambda w: w.get("subgroup") or "")
        r = dict(class_=cid, subject=subj_name.get(ws[0]["subject_id"]), hours=ws[0]["hours_per_week"],
                 division=DIV_SPLIT, room=rooms.get(ws[0].get("room_id")))
        for k, w in enumerate(ws[:3], 1):
            r[f"t{k}"] = t_name.get(w["teacher_id"])
        out.append(r)
    order = {c["id"]: ((c.get("grade") or 0), c["name"]) for c in classes}
    out.sort(key=lambda r: (order.get(r["class_"], (99, "")), r["subject"] or ""))
    for r in out:
        r["class"] = cls_name.get(r.pop("class_"))
    return out


# =================================================================== ИМПОРТ
def _read_sheet(wb, title):
    if title not in wb.sheetnames:
        return []
    ws = wb[title]
    cols = SHEETS[title]
    header = [(_key(c.value)) for c in ws[1]]
    idx = {}
    for h, f, _ in cols:
        k = _key(h)
        if k in header:
            idx[f] = header.index(k)
        else:   # допускаем сокращённые заголовки («Учитель», «Подгрупп»)
            for j, hh in enumerate(header):
                if hh and (hh.startswith(k.split(" (")[0]) or k.startswith(hh)) and j not in idx.values():
                    idx[f] = j
                    break
    rows = []
    for n, row in enumerate(ws.iter_rows(min_row=2, values_only=True), 2):
        rec = {f: (row[j] if j < len(row) else None) for f, j in idx.items()}
        if all(_blank(v) for v in rec.values()):
            continue
        rec["_row"] = n
        rows.append(rec)
    return rows


def import_workbook(content: bytes, current: dict, mode: str = "update"):
    """
    Разбирает заполненный шаблон.
    mode='update'  — добавить новые и обновить существующие (по названию), остальное не трогать;
    mode='replace' — справочники на загруженных листах заменяются целиком.
    Нагрузка: для классов, которые есть на листе «Нагрузка», старая нагрузка заменяется.
    Возвращает (changes: dict table -> rows, errors: list[str], summary: list[str]).
    """
    wb = load_workbook(io.BytesIO(content), data_only=True)
    errors, summary, changes = [], [], {}

    def merge(table, sheet_rows, key_field, build):
        existing = {} if mode == "replace" else {_key(r[key_field]): dict(r) for r in current.get(table, [])}
        old_by_key = {_key(r[key_field]): r for r in current.get(table, [])}
        added = updated = 0
        for sr in sheet_rows:
            k = _key(sr.get(key_field))
            if not k:
                errors.append(f"Лист «{_sheet_of(table)}», строка {sr['_row']}: не заполнено название")
                continue
            base = existing.get(k) or old_by_key.get(k)
            rec = build(sr, base)
            if rec is None:
                continue
            rec["id"] = base["id"] if base else str(uuid.uuid4())
            if k in existing:
                updated += 1
            else:
                added += 1
            existing[k] = rec
        changes[table] = list(existing.values())
        summary.append(f"{_sheet_of(table)}: добавлено {added}, обновлено {updated}, всего {len(existing)}")

    # --- Кабинеты
    rr = _read_sheet(wb, "Кабинеты")
    if rr:
        merge("rooms", rr, "name", lambda s, b: dict(
            name=_s(s.get("name")), room_type=(_s(s.get("room_type")) or (b or {}).get("room_type") or "общий").lower(),
            capacity=_i(s.get("capacity"), (b or {}).get("capacity"))))
    rooms_now = changes.get("rooms", current.get("rooms", []))
    room_id = {_key(r["name"]): r["id"] for r in rooms_now}

    # --- Предметы
    sr_ = _read_sheet(wb, "Предметы")
    def build_subject(s, b):
        name = _s(s.get("name")); dflt = DEFAULT_SUBJECTS.get(_key(name), (5, None))
        b = b or {}
        return dict(name=name, short=_s(s.get("short")) or b.get("short"),
                    difficulty=_i(s.get("difficulty"), b.get("difficulty") or dflt[0]),
                    room_type=_s(s.get("room_type")) or b.get("room_type") or dflt[1],
                    max_per_day=_i(s.get("max_per_day"), b.get("max_per_day") or 1),
                    allow_double=_yes(s.get("allow_double")) if not _blank(s.get("allow_double")) else bool(b.get("allow_double")))
    if sr_:
        merge("subjects", sr_, "name", build_subject)

    # --- Учителя
    tr = _read_sheet(wb, "Учителя")
    if tr:
        merge("teachers", tr, "full_name", lambda s, b: dict(
            full_name=_s(s.get("full_name")), short=_s(s.get("short")) or (b or {}).get("short") or _short_name(_s(s.get("full_name"))),
            max_lessons_per_day=_i(s.get("max_lessons_per_day"), (b or {}).get("max_lessons_per_day")),
            max_gaps_per_day=_i(s.get("max_gaps_per_day"), (b or {}).get("max_gaps_per_day")),
            color=_hex(s.get("color")) or (b or {}).get("color")))

    # --- Классы
    cr = _read_sheet(wb, "Классы")
    def build_class(s, b):
        b = b or {}
        name = _s(s.get("name"))
        grade = _i(s.get("grade"), b.get("grade"))
        if grade is None:
            digits = "".join(ch for ch in name if ch.isdigit())
            grade = int(digits) if digits else None
        if grade is None:
            errors.append(f"Лист «Классы», строка {s['_row']}: не указана параллель для {name}")
            return None
        hr = _s(s.get("home_room"))
        if hr and _key(hr) not in room_id:
            errors.append(f"Лист «Классы», строка {s['_row']}: кабинет «{hr}» не найден на листе «Кабинеты»")
        return dict(name=name, grade=grade, shift=_i(s.get("shift"), b.get("shift") or 1),
                    language=_s(s.get("language")) or b.get("language") or "каз",
                    students=_i(s.get("students"), b.get("students")),
                    groups_count=max(1, _i(s.get("groups_count"), b.get("groups_count") or 1)),
                    home_room_id=room_id.get(_key(hr)) if hr else b.get("home_room_id"),
                    first_lesson=_i(s.get("first_lesson"), b.get("first_lesson") or 1),
                    max_lessons_per_day=_i(s.get("max_lessons_per_day"), b.get("max_lessons_per_day")))
    if cr:
        merge("classes", cr, "name", build_class)

    # --- Нагрузка
    wr = _read_sheet(wb, "Нагрузка")
    if wr:
        classes_now = changes.get("classes", current.get("classes", []))
        teachers_now = changes.get("teachers", current.get("teachers", []))
        subjects_now = list(changes.get("subjects", current.get("subjects", [])))
        cid = {_key(c["name"]): c for c in classes_now}
        tid = {_key(t["full_name"]): t["id"] for t in teachers_now}
        tid.update({_key(t.get("short")): t["id"] for t in teachers_now if t.get("short")})
        sid = {_key(s["name"]): s["id"] for s in subjects_now}
        new_w, touched, auto_subj = [], set(), []
        for r in wr:
            row = r["_row"]
            c = cid.get(_key(r.get("class")))
            if not c:
                errors.append(f"Нагрузка, строка {row}: класс «{_s(r.get('class'))}» не найден"); continue
            sname = _s(r.get("subject"))
            if not sname:
                errors.append(f"Нагрузка, строка {row}: не указан предмет"); continue
            hours = _i(r.get("hours"))
            if not hours or hours < 1:
                errors.append(f"Нагрузка, строка {row}: часы в неделю должны быть числом ≥ 1"); continue
            tnames = [_s(r.get(f"t{k}")) for k in (1, 2, 3)]
            tnames = [t for t in tnames if t]
            missing = [t for t in tnames if _key(t) not in tid]
            if missing:
                errors.append(f"Нагрузка, строка {row}: учитель «{missing[0]}» не найден на листе «Учителя»"); continue
            if not tnames:
                errors.append(f"Нагрузка, строка {row}: не указан учитель"); continue
            if _key(sname) not in sid:      # создаём предмет автоматически
                s = build_subject({"name": sname, "_row": row}, None); s["id"] = str(uuid.uuid4())
                subjects_now.append(s); sid[_key(sname)] = s["id"]; auto_subj.append(sname)
            div = _key(r.get("division"))
            split = div.startswith("подгр") or div.startswith("дел") or div in ("да", "2", "3")
            room = _s(r.get("room"))
            rid = room_id.get(_key(room)) if room else None
            if room and not rid:
                errors.append(f"Нагрузка, строка {row}: кабинет «{room}» не найден (урок добавлен без кабинета)")
            touched.add(c["id"])
            if not split:
                new_w.append(dict(id=str(uuid.uuid4()), class_id=c["id"], subject_id=sid[_key(sname)],
                                  teacher_id=tid[_key(tnames[0])], room_id=rid, hours_per_week=hours,
                                  subgroup=None, split_key=None))
                continue
            n = max(len(tnames), int(c.get("groups_count") or 1))
            if len(tnames) < 2:
                errors.append(f"Нагрузка, строка {row}: {c['name']} «{sname}» делится на подгруппы — "
                              f"укажите учителя для каждой подгруппы (нужно {max(2, n)})"); continue
            if len({_key(t) for t in tnames}) < len(tnames):
                errors.append(f"Нагрузка, строка {row}: у подгрупп одинаковый учитель — подгруппы идут одновременно, "
                              f"нужны разные учителя"); continue
            if n > len(tnames):
                errors.append(f"Нагрузка, строка {row}: класс {c['name']} делится на {n} подгруппы, "
                              f"а учителей указано {len(tnames)}")
            for k, t in enumerate(tnames, 1):
                new_w.append(dict(id=str(uuid.uuid4()), class_id=c["id"], subject_id=sid[_key(sname)],
                                  teacher_id=tid[_key(t)], room_id=rid, hours_per_week=hours,
                                  subgroup=f"{k} гр", split_key=sname))
        if auto_subj:
            changes["subjects"] = subjects_now
            summary.append("Автоматически созданы предметы: " + ", ".join(dict.fromkeys(auto_subj)))
        keep = [w for w in current.get("workloads", []) if w["class_id"] not in touched]
        changes["workloads"] = keep + new_w
        summary.append(f"Нагрузка: {len(new_w)} строк для {len(touched)} классов")
    if not changes:
        errors.append("В файле не найдено ни одного заполненного листа шаблона")
    return changes, errors, summary


def _hex(v):
    v = (_s(v) or "").lstrip("#").upper()
    return v if len(v) == 6 and all(ch in "0123456789ABCDEF" for ch in v) else None


def _short_name(full):
    if not full:
        return None
    p = full.split()
    if len(p) >= 2:
        return p[0] + " " + ".".join(x[0] for x in p[1:3]) + "."
    return full


def _sheet_of(table):
    return {"rooms": "Кабинеты", "subjects": "Предметы", "teachers": "Учителя", "classes": "Классы"}.get(table, table)


# =================================================================== ВЫГРУЗКА РАСПИСАНИЯ
def export_schedule(data: dict, lessons: list, title: str = "") -> bytes:
    """Расписание всей школы в Excel. Каждый учитель (и его предметы) — свой цвет на всех листах;
    совпадения (учитель / кабинет / класс в одно время) — красным с пометкой «⚠ СОВПАДЕНИЕ»."""
    from openpyxl.styles import GradientFill
    from colors import CONFLICT_FILL, CONFLICT_TEXT, teacher_colors
    from solver import find_conflicts

    s = data.get("settings") or {}
    D = int(s.get("days_per_week") or 5)
    bells = sorted(data.get("bells", []), key=lambda b: b["lesson_no"])
    lnos = [b["lesson_no"] for b in bells] or sorted({int(x["lesson_no"]) for x in lessons}) or list(range(1, 8))
    btime = {b["lesson_no"]: f'{str(b["start_time"])[:5]}–{str(b["end_time"])[:5]}' for b in bells}
    subj = {x["id"]: (x.get("short") or x["name"]) for x in data["subjects"]}
    subj_full = {x["id"]: x["name"] for x in data["subjects"]}
    teach = {t["id"]: (t.get("short") or t["full_name"]) for t in data["teachers"]}
    t_full = {t["id"]: t["full_name"] for t in data["teachers"]}
    room = {r["id"]: r["name"] for r in data.get("rooms", [])}
    classes = sorted(data["classes"], key=lambda c: ((c.get("grade") or 0), c["name"]))
    cname = {c["id"]: c["name"] for c in classes}
    tcol = teacher_colors(data["teachers"])
    conf_msgs, marks = find_conflicts(data, lessons)

    by_class, by_teacher, by_room = {}, {}, {}
    for i, x in enumerate(lessons):
        k = (int(x["day"]), int(x["lesson_no"]))
        by_class.setdefault((x["class_id"],) + k, []).append(i)
        by_teacher.setdefault((x["teacher_id"],) + k, []).append(i)
        if x.get("room_id"):
            by_room.setdefault((x["room_id"],) + k, []).append(i)

    def txt_class(i):
        x = lessons[i]
        sg = " (гр)" if x.get("split_key") else ""
        return f'{subj.get(x["subject_id"], "")}{sg}\n{teach.get(x["teacher_id"], "")} · {room.get(x.get("room_id"), "—")}'

    def txt_teacher(i):
        x = lessons[i]
        return f'{cname.get(x["class_id"], "")} {subj.get(x["subject_id"], "")}\n{room.get(x.get("room_id"), "—")}'

    def txt_room(i):
        x = lessons[i]
        return f'{cname.get(x["class_id"], "")} {subj.get(x["subject_id"], "")}\n{teach.get(x["teacher_id"], "")}'

    wrap = Alignment(wrap_text=True, vertical="center", horizontal="center")
    head_fill = PatternFill("solid", fgColor="1F4E78")
    THICK = Side(style="medium", color="1F4E78")

    def paint(c, ix, text_fn, size=9):
        """Заполнить ячейку уроками ix: цвет учителя или красный при совпадении."""
        if not ix:
            c.value = ""
            return 0
        reasons = sorted({r for i in ix for r in marks.get(i, [])})
        body = "\n".join(text_fn(i) for i in ix)
        if reasons:
            c.value = f"{CONFLICT_TEXT} ({', '.join(reasons)})\n{body}"
            c.fill = PatternFill("solid", fgColor=CONFLICT_FILL)
            c.font = Font(size=size, bold=True, color="FFFFFF")
            return len(ix) * 2 + 1
        c.value = body
        cols = list(dict.fromkeys(tcol.get(lessons[i]["teacher_id"], "FFFFFF") for i in ix))
        if len(cols) == 1:
            c.fill = PatternFill("solid", fgColor=cols[0])
        else:   # подгруппы с разными учителями — ячейка из двух цветов
            c.fill = GradientFill(type="linear", degree=0, stop=cols[:2] if len(cols) == 2 else cols[:3])
        c.font = Font(size=size)
        return len(ix) * 2

    def header(ws, row, values, widths=None):
        for j, v in enumerate(values, 1):
            c = ws.cell(row=row, column=j, value=v)
            c.fill, c.font, c.border, c.alignment = head_fill, HDR_FONT, BORDER, wrap
            if widths:
                ws.column_dimensions[get_column_letter(j)].width = widths[j - 1]

    def title_row(ws, text, ncol):
        ws.cell(row=1, column=1, value=text).font = Font(bold=True, size=14)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(ncol, 1))

    school = s.get("school_name") or "Школа"
    full_title = f"{school} — расписание уроков {s.get('academic_year') or ''} {('· ' + title) if title else ''}".strip()
    status = (f"⚠ Найдено совпадений: {len(conf_msgs)} — см. лист «Совпадения»" if conf_msgs
              else "✅ Совпадений нет: учителя, кабинеты и классы не пересекаются")

    wb = Workbook()
    # 1) Вся школа: строки = день × урок, столбцы = классы
    ws = wb.active
    ws.title = "Вся школа"
    title_row(ws, full_title, len(classes) + 3)
    ws.cell(row=2, column=1, value=status).font = Font(bold=True, color="C00000" if conf_msgs else "00703C")
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max(len(classes) + 3, 1))
    header(ws, 3, ["День", "№", "Время"] + [c["name"] for c in classes], [13, 4, 12] + [22] * len(classes))
    r = 4
    for d in range(D):
        start = r
        for li, l in enumerate(lnos):
            ws.cell(row=r, column=2, value=l)
            ws.cell(row=r, column=3, value=btime.get(l, ""))
            lines = 2
            for j, c in enumerate(classes, 4):
                lines = max(lines, paint(ws.cell(row=r, column=j), by_class.get((c["id"], d, l), []), txt_class))
            for j in range(1, len(classes) + 4):
                x = ws.cell(row=r, column=j)
                x.alignment = wrap
                x.border = Border(left=THIN, right=THIN, bottom=THIN, top=THICK if li == 0 else THIN)
            ws.row_dimensions[r].height = 13 * lines + 4
            r += 1
        ws.cell(row=start, column=1, value=DAY_NAMES[d]).font = Font(bold=True)
        ws.merge_cells(start_row=start, start_column=1, end_row=r - 1, end_column=1)
        ws.cell(row=start, column=1).alignment = Alignment(text_rotation=90, vertical="center", horizontal="center")
    ws.freeze_panes = "D4"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # 2) По классам — блок на каждый класс
    wc = wb.create_sheet("По классам")
    title_row(wc, full_title, D + 2)
    r = 3
    for c in classes:
        wc.cell(row=r, column=1, value=f"Класс {c['name']}").font = Font(bold=True, size=13)
        r += 1
        header(wc, r, ["№", "Время"] + DAY_NAMES[:D], [5, 12] + [24] * D)
        r += 1
        for l in lnos:
            wc.cell(row=r, column=1, value=l); wc.cell(row=r, column=2, value=btime.get(l, ""))
            lines = 2
            for d in range(D):
                lines = max(lines, paint(wc.cell(row=r, column=3 + d), by_class.get((c["id"], d, l), []), txt_class, 10))
            for j in range(1, D + 3):
                x = wc.cell(row=r, column=j); x.border, x.alignment = BORDER, wrap
            wc.row_dimensions[r].height = 14 * lines + 4
            r += 1
        r += 2

    # 3) По учителям: строка учителя окрашена его цветом
    wt = wb.create_sheet("По учителям")
    title_row(wt, full_title, 2 + D * len(lnos))
    header(wt, 2, ["Учитель", "Часов"] + [f"{DAY_NAMES[d][:2]} {l}" for d in range(D) for l in lnos],
           [28, 7] + [10] * (D * len(lnos)))
    r = 3
    for t in sorted(data["teachers"], key=lambda t: t["full_name"]):
        n = sum(len(v) for k, v in by_teacher.items() if k[0] == t["id"])
        if not n:
            continue
        nc = wt.cell(row=r, column=1, value=t["full_name"])
        nc.fill = PatternFill("solid", fgColor=tcol.get(t["id"], "FFFFFF")); nc.font = Font(bold=True)
        wt.cell(row=r, column=2, value=n)
        j, lines = 3, 2
        for d in range(D):
            for li, l in enumerate(lnos):
                x = wt.cell(row=r, column=j)
                lines = max(lines, paint(x, by_teacher.get((t["id"], d, l), []), txt_teacher, 8))
                x.alignment = wrap
                x.border = Border(left=THICK if li == 0 else THIN, right=THIN, top=THIN, bottom=THIN)
                j += 1
        wt.cell(row=r, column=1).border = BORDER; wt.cell(row=r, column=2).border = BORDER
        wt.row_dimensions[r].height = 12 * lines + 4
        r += 1
    wt.freeze_panes = "C3"

    # 4) По кабинетам: занятость кабинета, цвет — учитель
    wr_ = wb.create_sheet("По кабинетам")
    title_row(wr_, full_title, 1 + D * len(lnos))
    header(wr_, 2, ["Кабинет"] + [f"{DAY_NAMES[d][:2]} {l}" for d in range(D) for l in lnos],
           [16] + [10] * (D * len(lnos)))
    r = 3
    for rm in sorted(data.get("rooms", []), key=lambda r: r["name"]):
        wr_.cell(row=r, column=1, value=rm["name"]).border = BORDER
        j, lines = 2, 2
        for d in range(D):
            for li, l in enumerate(lnos):
                x = wr_.cell(row=r, column=j)
                lines = max(lines, paint(x, by_room.get((rm["id"], d, l), []), txt_room, 8))
                x.alignment = wrap
                x.border = Border(left=THICK if li == 0 else THIN, right=THIN, top=THIN, bottom=THIN)
                j += 1
        wr_.row_dimensions[r].height = 12 * lines + 4
        r += 1
    wr_.freeze_panes = "B3"

    # 5) Совпадения
    wx = wb.create_sheet("Совпадения")
    header(wx, 1, ["№", "Совпадение"], [5, 130])
    if conf_msgs:
        for i, m in enumerate(conf_msgs, 2):
            wx.cell(row=i, column=1, value=i - 1).border = BORDER
            c = wx.cell(row=i, column=2, value=m)
            c.border, c.fill, c.font = BORDER, PatternFill("solid", fgColor="FFC7CE"), Font(color="9C0006")
    else:
        c = wx.cell(row=2, column=2, value="✅ Совпадений нет: ни один учитель, кабинет или класс не занят дважды в одно время")
        c.font = Font(bold=True, color="00703C")

    # 6) Цвета учителей (легенда)
    wg = wb.create_sheet("Цвета учителей")
    header(wg, 1, ["Учитель", "Цвет", "Предметы", "Классы", "Часов"], [34, 10, 50, 40, 8])
    r = 2
    for t in sorted(data["teachers"], key=lambda t: t["full_name"]):
        mine = [x for x in lessons if x["teacher_id"] == t["id"]]
        fill = PatternFill("solid", fgColor=tcol.get(t["id"], "FFFFFF"))
        vals = [t["full_name"], "", ", ".join(dict.fromkeys(subj_full.get(x["subject_id"], "") for x in mine)),
                ", ".join(sorted({cname.get(x["class_id"], "") for x in mine},
                                 key=lambda n: (int("".join(ch for ch in n if ch.isdigit()) or 0), n))),
                len(mine)]
        for j, v in enumerate(vals, 1):
            c = wg.cell(row=r, column=j, value=v)
            c.border, c.fill, c.alignment = BORDER, fill, Alignment(wrap_text=True, vertical="center")
        r += 1
    wg.freeze_panes = "A2"

    # 7) Плоский список
    wl = wb.create_sheet("Список уроков")
    header(wl, 1, ["Класс", "День", "№ урока", "Время", "Предмет", "Подгруппа", "Учитель", "Кабинет", "Совпадение"],
           [8, 13, 8, 12, 26, 10, 28, 14, 22])
    order = {c["id"]: i for i, c in enumerate(classes)}
    idx = sorted(range(len(lessons)), key=lambda i: (order.get(lessons[i]["class_id"], 999),
                                                     int(lessons[i]["day"]), int(lessons[i]["lesson_no"])))
    for row, i in enumerate(idx, 2):
        x = lessons[i]
        bad = marks.get(i)
        vals = [cname.get(x["class_id"]), DAY_NAMES[int(x["day"])], int(x["lesson_no"]), btime.get(int(x["lesson_no"]), ""),
                subj_full.get(x["subject_id"]), "да" if x.get("split_key") else "", t_full.get(x["teacher_id"]),
                room.get(x.get("room_id")), ("⚠ " + ", ".join(sorted(set(bad)))) if bad else ""]
        fill = PatternFill("solid", fgColor=CONFLICT_FILL if bad else tcol.get(x["teacher_id"], "FFFFFF"))
        for j, v in enumerate(vals, 1):
            c = wl.cell(row=row, column=j, value=v)
            c.border, c.fill = BORDER, fill
    wl.auto_filter.ref = f"A1:I{max(2, len(lessons) + 1)}"
    wl.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
