"""
Составитель расписания для казахстанской школы.
Streamlit + Supabase + собственный алгоритм автосоставления (solver.py).
Запуск:  streamlit run app.py
"""
import io
import json
import uuid
from datetime import datetime

import pandas as pd
import streamlit as st

import db
import demo_data
import excel_io
from colors import CONFLICT_FILL, teacher_colors
from solver import DAY_NAMES, DEFAULT_MAX_PER_DAY, check_lessons, find_conflicts, solve

st.set_page_config(page_title="Расписание школы РК", page_icon="📅", layout="wide")


# ---------------------------------------------------------------- store
def store():
    if "store" not in st.session_state:
        try:
            st.session_state.store = db.get_store(st.secrets)
        except Exception as e:   # нет secrets.toml или ошибка подключения
            st.session_state.store_error = str(e)
            st.session_state.store = db.LocalStore()
    return st.session_state.store


S = store()


def data():
    return S.load_all()


def toast(msg, icon="✅"):
    try:
        st.toast(msg, icon=icon)
    except Exception:
        st.success(msg)


# ---------------------------------------------------------------- helpers
def label_maps(rows, label="name"):
    id2l = {r["id"]: r[label] for r in rows}
    l2id = {v: k for k, v in id2l.items()}
    return id2l, l2id


def edit_table(table, rows, columns, config=None, fk=None, key=None, help_text=None):
    """Универсальный редактор справочника. fk = {col: rows_of_target, label_key}."""
    fk = fk or {}
    df = pd.DataFrame(rows, columns=["id"] + columns) if rows else pd.DataFrame(columns=["id"] + columns)
    cfg = {"id": None}
    cfg.update(config or {})
    rev = {}
    for col, (target, lab) in fk.items():
        id2l, l2id = label_maps(target, lab)
        df[col] = df[col].map(lambda v: id2l.get(v) if v else None)
        rev[col] = l2id
        if col not in cfg:
            cfg[col] = st.column_config.SelectboxColumn(col, options=sorted(l2id.keys()))
    if help_text:
        st.caption(help_text)
    edited = st.data_editor(df, column_config=cfg, num_rows="dynamic", use_container_width=True,
                            key=key or f"ed_{table}", hide_index=True)
    if st.button("💾 Сохранить", key=f"save_{key or table}", type="primary"):
        out = edited.copy()
        for col, l2id in rev.items():
            out[col] = out[col].map(lambda v: l2id.get(v) if isinstance(v, str) else None)
        recs = [r for r in out.to_dict("records") if any(db.clean(r.get(c)) is not None for c in columns)]
        try:
            S.replace(table, recs)
            toast(f"Сохранено: {len(recs)} записей")
            st.rerun()
        except Exception as e:
            msg = str(e)
            if "color" in msg or "groups_count" in msg:
                msg += (" — база создана старой версией схемы. Выполните в Supabase → SQL Editor:\n"
                        "alter table classes add column if not exists groups_count int not null default 1;\n"
                        "alter table teachers add column if not exists color text;")
            st.error(f"Ошибка сохранения: {msg}")


def styled_grid(rows, cols, cellmap, text_fn, tcol, marks, lessons):
    """Таблица с цветами: цвет учителя; при совпадении — красный и «⚠ СОВПАДЕНИЕ»."""
    txt = pd.DataFrame("", index=rows, columns=cols)
    css = pd.DataFrame("", index=rows, columns=cols)
    for (r, c), ix in cellmap.items():
        if r not in txt.index or c not in txt.columns or not ix:
            continue
        reasons = sorted({x for i in ix for x in marks.get(i, [])})
        body = " | ".join(text_fn(i) for i in ix)
        if reasons:
            txt.loc[r, c] = f"⚠ СОВПАДЕНИЕ ({', '.join(reasons)}): {body}"
            css.loc[r, c] = f"background-color: #{CONFLICT_FILL}; color: white; font-weight: bold"
        else:
            txt.loc[r, c] = body
            css.loc[r, c] = f"background-color: #{tcol.get(lessons[ix[0]]['teacher_id'], 'FFFFFF')}; color: black"
    return txt.style.apply(lambda _: css, axis=None)


def grid_for(lessons, D, entity_col, entity_id, text_fn, bells, tcol, marks):
    """Цветная сетка день × урок для одного класса / учителя / кабинета."""
    lessons_no = sorted({b["lesson_no"] for b in bells}) or sorted({int(x["lesson_no"]) for x in lessons}) or list(range(1, 8))
    btime = {b["lesson_no"]: f'{str(b["start_time"])[:5]}–{str(b["end_time"])[:5]}' for b in bells}
    rows = [f"{l} ({btime.get(l, '')})" for l in lessons_no]
    cellmap = {}
    for i, x in enumerate(lessons):
        if x.get(entity_col) != entity_id:
            continue
        r = f'{int(x["lesson_no"])} ({btime.get(int(x["lesson_no"]), "")})'
        cellmap.setdefault((r, DAY_NAMES[int(x["day"])]), []).append(i)
    return styled_grid(rows, DAY_NAMES[:D], cellmap, text_fn, tcol, marks, lessons)


def color_legend(d, lessons, tcol):
    subj_full = {s["id"]: s["name"] for s in d["subjects"]}
    chips = []
    for t in sorted(d["teachers"], key=lambda t: t["full_name"]):
        subs = list(dict.fromkeys(subj_full.get(x["subject_id"], "") for x in lessons if x["teacher_id"] == t["id"]))
        if not subs:
            continue
        chips.append(f'<span style="background:#{tcol[t["id"]]};color:#000;padding:3px 8px;border-radius:6px;'
                     f'margin:2px;display:inline-block;font-size:0.85em">{t["full_name"]} — {", ".join(subs)}</span>')
    st.markdown(" ".join(chips), unsafe_allow_html=True)


def name_funcs(d):
    subj = {s["id"]: (s.get("short") or s["name"]) for s in d["subjects"]}
    teach = {t["id"]: (t.get("short") or t["full_name"]) for t in d["teachers"]}
    room = {r["id"]: r["name"] for r in d["rooms"]}
    cls = {c["id"]: c["name"] for c in d["classes"]}
    return subj, teach, room, cls


# ---------------------------------------------------------------- sidebar
st.sidebar.title("📅 Расписание РК")
src = "Supabase ✅" if S.kind == "supabase" else "Локальный файл ⚠️"
st.sidebar.caption(f"Хранилище: **{src}**")
if st.session_state.get("store_error"):
    st.sidebar.warning("Не удалось подключиться к Supabase — работаю локально.")
PAGES = ["🏫 Школа и звонки", "📚 Справочники", "⛔ Ограничения", "🧮 Нагрузка",
         "⚙️ Автосоставление", "📅 Расписание", "💾 Импорт / экспорт"]
page = st.sidebar.radio("Раздел", PAGES)
st.sidebar.markdown("👨‍💻 **Автор программы: Шайхимов А.А.**")
st.sidebar.markdown("---")
st.sidebar.caption("Порядок работы: звонки → справочники → ограничения → нагрузка → автосоставление.")

d = data()
settings = d["settings"]
D = int(settings.get("days_per_week") or 5)

# ================================================================ 1. Школа
if page == PAGES[0]:
    st.header("🏫 Школа и звонки")
    with st.form("settings"):
        c1, c2, c3 = st.columns(3)
        name = c1.text_input("Название школы", settings.get("school_name") or "")
        year = c2.text_input("Учебный год", settings.get("academic_year") or "")
        days = c3.selectbox("Учебная неделя", [5, 6], index=0 if D == 5 else 1,
                            format_func=lambda x: f"{x}-дневная")
        c4, c5 = st.columns(2)
        lpd = c4.number_input("Уроков в день (макс. в сетке)", 4, 14, int(settings.get("lessons_per_day") or 7))
        thr = c5.number_input("Порог «трудного» предмета (балл)", 1, 15, int(settings.get("hard_threshold") or 8),
                              help="Предметы с баллом ≥ порога алгоритм ставит на 2–4 уроки")
        if st.form_submit_button("💾 Сохранить настройки", type="primary"):
            S.save_settings(dict(school_name=name, academic_year=year, days_per_week=days,
                                 lessons_per_day=lpd, hard_threshold=thr))
            toast("Настройки сохранены"); st.rerun()

    st.subheader("Звонки")
    c1, c2, c3, c4 = st.columns(4)
    start = c1.text_input("Начало 1-го урока", "08:00")
    dur = c2.number_input("Длина урока, мин", 30, 60, 45)
    brk = c3.number_input("Перемена, мин", 5, 30, 10)
    big = c4.text_input("Большие перемены (после урока:мин)", "3:20",
                        help="Например «3:20» или «2:15,4:15» (п.75 СП: 30 мин или две по 15)")
    if st.button("⚡ Быстрое заполнение звонков"):
        bigmap = {}
        for part in big.split(","):
            if ":" in part:
                a, b = part.split(":")
                bigmap[int(a)] = int(b)
        h, m = map(int, start.split(":"))
        t = h * 60 + m
        rows = []
        for i in range(1, int(lpd) + 1):
            s_, e_ = t, t + dur
            rows.append(dict(lesson_no=i, start_time=f"{s_ // 60:02d}:{s_ % 60:02d}",
                             end_time=f"{e_ // 60:02d}:{e_ % 60:02d}", shift=1))
            t = e_ + bigmap.get(i, brk)
        S.replace("bells", rows); toast("Звонки заполнены"); st.rerun()
    edit_table("bells", sorted(d["bells"], key=lambda b: b["lesson_no"]),
               ["lesson_no", "start_time", "end_time", "shift"],
               config={"lesson_no": st.column_config.NumberColumn("№ урока", min_value=1, max_value=14),
                       "start_time": st.column_config.TextColumn("Начало (ЧЧ:ММ)"),
                       "end_time": st.column_config.TextColumn("Конец (ЧЧ:ММ)"),
                       "shift": st.column_config.SelectboxColumn("Смена", options=[1, 2])},
               help_text="Для второй смены добавьте уроки с номерами 8–14 и у классов 2 смены укажите «первый урок» = 8.")

    st.info("**Нормы СП «Санитарно-эпидемиологические требования к объектам образования» (ҚР ДСМ-76):** "
            "урок не более 45 мин; 1 класс — ступенчатый режим (сентябрь 3 урока по 35 мин); "
            "перемены не менее 5 мин, большая перемена 30 мин (или две по 15); "
            "сдвоенные уроки в начальной школе не допускаются; учитывается шкала трудности предметов (Прил. 4).")

# ================================================================ 2. Справочники
elif page == PAGES[1]:
    st.header("📚 Справочники")
    t1, t2, t3, t4 = st.tabs(["Кабинеты", "Классы", "Предметы", "Учителя"])
    room_types = sorted({(r.get("room_type") or "общий") for r in d["rooms"]} |
                        {"общий", "информатика", "химия", "физика", "биология", "спортзал", "английский",
                         "труд", "актовый зал"})
    with t1:
        edit_table("rooms", d["rooms"], ["name", "room_type", "capacity"],
                   config={"name": st.column_config.TextColumn("Кабинет", required=True),
                           "room_type": st.column_config.SelectboxColumn("Тип", options=room_types),
                           "capacity": st.column_config.NumberColumn("Мест", min_value=1)},
                   help_text="Тип кабинета связывает его с предметами (например «информатика», «спортзал»).")
    with t2:
        edit_table("classes", sorted(d["classes"], key=lambda c: (c.get("grade") or 0, c["name"])),
                   ["name", "grade", "shift", "language", "students", "groups_count", "home_room_id",
                    "first_lesson", "max_lessons_per_day"],
                   config={"name": st.column_config.TextColumn("Класс", required=True),
                           "grade": st.column_config.NumberColumn("Параллель", min_value=0, max_value=12),
                           "shift": st.column_config.SelectboxColumn("Смена", options=[1, 2]),
                           "language": st.column_config.SelectboxColumn("Язык обучения", options=["каз", "рус", "англ"]),
                           "students": st.column_config.NumberColumn("Учащихся", min_value=0),
                           "groups_count": st.column_config.SelectboxColumn(
                               "Подгрупп", options=[1, 2, 3], help="1 — класс не делится; 2–3 — деление на подгруппы"),
                           "home_room_id": st.column_config.SelectboxColumn(
                               "Домашний кабинет", options=sorted(r["name"] for r in d["rooms"])),
                           "first_lesson": st.column_config.NumberColumn("Первый урок", min_value=1, max_value=14),
                           "max_lessons_per_day": st.column_config.NumberColumn(
                               "Макс. уроков в день", help="Пусто = норма по параллели")},
                   fk={"home_room_id": (d["rooms"], "name")},
                   help_text="Норма уроков в день по умолчанию: 1 кл — 5, 2–6 кл — 6, 7–11 кл — 7. "
                             "«Подгрупп» — на сколько групп делится класс (для английского, информатики, труда).")
    with t3:
        edit_table("subjects", sorted(d["subjects"], key=lambda s: s["name"]),
                   ["name", "short", "difficulty", "room_type", "max_per_day", "allow_double"],
                   config={"name": st.column_config.TextColumn("Предмет", required=True),
                           "short": st.column_config.TextColumn("Сокр."),
                           "difficulty": st.column_config.NumberColumn("Балл трудности", min_value=1, max_value=15,
                                                                       help="Шкала трудности (Прил. 4 СП ҚР ДСМ-76)"),
                           "room_type": st.column_config.SelectboxColumn("Нужен кабинет", options=room_types),
                           "max_per_day": st.column_config.NumberColumn("Макс. в день", min_value=1, max_value=3),
                           "allow_double": st.column_config.CheckboxColumn("Сдвоенный (5–11)")})
    with t4:
        edit_table("teachers", sorted(d["teachers"], key=lambda t: t["full_name"]),
                   ["full_name", "short", "max_lessons_per_day", "max_gaps_per_day", "color"],
                   config={"full_name": st.column_config.TextColumn("ФИО", required=True),
                           "short": st.column_config.TextColumn("Сокращение"),
                           "max_lessons_per_day": st.column_config.NumberColumn("Макс. уроков в день", min_value=1),
                           "max_gaps_per_day": st.column_config.NumberColumn("Макс. окон в день", min_value=0),
                           "color": st.column_config.TextColumn(
                               "Цвет (необяз.)", help="HEX, например FFD6A5. Пусто — цвет назначится автоматически")})

# ================================================================ 3. Ограничения
elif page == PAGES[2]:
    st.header("⛔ Ограничения по времени")
    st.caption("Отметьте ✔ ячейки, когда учитель / класс / кабинет **недоступен** (методический день, совместительство, ремонт).")
    kind = st.radio("Для кого", ["teacher", "class", "room"], horizontal=True,
                    format_func={"teacher": "Учителя", "class": "Классы", "room": "Кабинеты"}.get)
    src_rows = {"teacher": d["teachers"], "class": d["classes"], "room": d["rooms"]}[kind]
    lab = "full_name" if kind == "teacher" else "name"
    if not src_rows:
        st.warning("Справочник пуст.")
    else:
        ent = st.selectbox("Выберите", sorted(src_rows, key=lambda r: r[lab]), format_func=lambda r: r[lab])
        lessons_no = sorted({b["lesson_no"] for b in d["bells"]}) or list(range(1, int(settings["lessons_per_day"]) + 1))
        blocked = {(u["day"], u["lesson_no"]) for u in d["unavailability"]
                   if u["entity_type"] == kind and u["entity_id"] == ent["id"]}
        grid = pd.DataFrame({DAY_NAMES[dd]: [(dd, l) in blocked for l in lessons_no] for dd in range(D)},
                            index=[f"{l} урок" for l in lessons_no])
        ed = st.data_editor(grid, use_container_width=True, key=f"un_{kind}_{ent['id']}")
        c1, c2 = st.columns([1, 4])
        if c1.button("💾 Сохранить", type="primary"):
            others = [u for u in d["unavailability"] if not (u["entity_type"] == kind and u["entity_id"] == ent["id"])]
            new = []
            for dd in range(D):
                for i, l in enumerate(lessons_no):
                    if bool(ed.iloc[i, dd]):
                        new.append(dict(entity_type=kind, entity_id=ent["id"], day=dd, lesson_no=l))
            S.replace("unavailability", others + new); toast("Ограничения сохранены"); st.rerun()
        if kind == "teacher":
            c2.caption("Лимиты «макс. уроков в день» и «макс. окон» задаются в Справочники → Учителя.")
        total = pd.DataFrame([{"Тип": u["entity_type"], "Объект": u["entity_id"], "День": DAY_NAMES[u["day"]],
                               "Урок": u["lesson_no"]} for u in d["unavailability"]])
        with st.expander(f"Все запреты ({len(total)})"):
            names = {**{t["id"]: t["full_name"] for t in d["teachers"]}, **{c["id"]: c["name"] for c in d["classes"]},
                     **{r["id"]: r["name"] for r in d["rooms"]}}
            if len(total):
                total["Объект"] = total["Объект"].map(names)
                st.dataframe(total, use_container_width=True, hide_index=True)

# ================================================================ 4. Нагрузка
elif page == PAGES[3]:
    st.header("🧮 Нагрузка (учебный план)")
    if not (d["classes"] and d["subjects"] and d["teachers"]):
        st.warning("Сначала заполните классы, предметы и учителей.")
    else:
        cls_sorted = sorted(d["classes"], key=lambda c: ((c.get("grade") or 0), c["name"]))
        f = st.multiselect("Фильтр по классам", [c["name"] for c in cls_sorted])
        cid_f = {c["id"] for c in cls_sorted if c["name"] in f}
        shown = [w for w in d["workloads"] if not f or w["class_id"] in cid_f]
        hidden = [w for w in d["workloads"] if f and w["class_id"] not in cid_f]
        subj_by = {x["id"]: x["name"] for x in d["subjects"]}
        t_by = {x["id"]: x["full_name"] for x in d["teachers"]}
        r_by = {x["id"]: x["name"] for x in d["rooms"]}
        c_by = {x["id"]: x for x in d["classes"]}

        # ---- добавить предмет классу: общий или по подгруппам
        with st.expander("➕ Добавить предмет классу", expanded=not d["workloads"]):
            a1, a2, a3 = st.columns([1, 2, 1])
            cl = a1.selectbox("Класс", cls_sorted, format_func=lambda c: c["name"], key="add_cl")
            sb = a2.selectbox("Предмет", sorted(d["subjects"], key=lambda x: x["name"]),
                              format_func=lambda x: x["name"], key="add_sb")
            hrs = a3.number_input("Часов в неделю", 1, 12, 2, key="add_h")
            ng = int(cl.get("groups_count") or 1)
            mode = st.radio("Как проводится", ["Общим классом", "По подгруппам"], horizontal=True, key="add_mode",
                            help=f"Класс {cl['name']} делится на {ng} подгр. (меняется в Справочники → Классы)")
            n_t = 1 if mode == "Общим классом" else max(2, ng)
            tcols = st.columns(n_t + 1)
            tsel = []
            teachers_sorted = sorted(d["teachers"], key=lambda x: x["full_name"])
            for k in range(n_t):
                lbl = "Учитель" if n_t == 1 else f"Учитель {k + 1} гр"
                tsel.append(tcols[k].selectbox(lbl, teachers_sorted, format_func=lambda x: x["full_name"],
                                               key=f"add_t{k}", index=min(k, len(teachers_sorted) - 1)))
            rm = tcols[-1].selectbox("Кабинет (необязательно)", [None] + sorted(d["rooms"], key=lambda x: x["name"]),
                                     format_func=lambda x: "— авто —" if x is None else x["name"], key="add_r")
            if st.button("Добавить", type="primary", key="add_btn"):
                ids = [t["id"] for t in tsel]
                if len(set(ids)) < len(ids):
                    st.error("У подгрупп должны быть разные учителя — подгруппы идут одновременно.")
                else:
                    rest = [w for w in d["workloads"] if not (w["class_id"] == cl["id"] and w["subject_id"] == sb["id"])]
                    new = []
                    for k, t in enumerate(tsel, 1):
                        new.append(dict(id=str(uuid.uuid4()), class_id=cl["id"], subject_id=sb["id"], teacher_id=t["id"],
                                        room_id=rm["id"] if rm else None, hours_per_week=int(hrs),
                                        subgroup=None if n_t == 1 else f"{k} гр",
                                        split_key=None if n_t == 1 else sb["name"]))
                    S.replace("workloads", rest + new)
                    toast(f"{cl['name']}: «{sb['name']}» — {'общим классом' if n_t == 1 else f'{n_t} подгруппы'}")
                    st.rerun()

        # ---- наглядная таблица: предмет класса — общий или по подгруппам
        grp = {}
        for w in shown:
            k = (w["class_id"], w["subject_id"], w.get("split_key") or "")
            grp.setdefault(k, []).append(w)
        view_rows = []
        for (cid_, sid_, sk), ws in grp.items():
            ws = sorted(ws, key=lambda w: w.get("subgroup") or "")
            view_rows.append({"Класс": c_by.get(cid_, {}).get("name"), "Предмет": subj_by.get(sid_),
                              "Часов": ws[0]["hours_per_week"],
                              "Проведение": f"Подгруппы ({len(ws)})" if sk else "Общий класс",
                              "Учителя": "; ".join(f'{w.get("subgroup") + ": " if w.get("subgroup") else ""}{t_by.get(w["teacher_id"], "?")}' for w in ws),
                              "Кабинет": r_by.get(ws[0].get("room_id"), "авто"),
                              "_g": (c_by.get(cid_, {}).get("grade") or 0)})
        if view_rows:
            vdf = pd.DataFrame(view_rows).sort_values(["_g", "Класс", "Предмет"]).drop(columns="_g")
            st.dataframe(vdf, hide_index=True, use_container_width=True)

        with st.expander("🔧 Расширенный редактор нагрузки (построчно)"):
            df_cfg = {"class_id": st.column_config.SelectboxColumn("Класс", options=[c["name"] for c in cls_sorted], required=True),
                      "subject_id": st.column_config.SelectboxColumn("Предмет", options=sorted(s["name"] for s in d["subjects"]), required=True),
                      "teacher_id": st.column_config.SelectboxColumn("Учитель", options=sorted(t["full_name"] for t in d["teachers"]), required=True),
                      "room_id": st.column_config.SelectboxColumn("Кабинет (жёстко)", options=sorted(r["name"] for r in d["rooms"])),
                      "hours_per_week": st.column_config.NumberColumn("Часов в неделю", min_value=1, max_value=12, required=True),
                      "subgroup": st.column_config.TextColumn("Подгруппа", help="1 гр / 2 гр"),
                      "split_key": st.column_config.TextColumn("Ключ деления",
                                                               help="Одинаковый ключ у подгрупп класса — они идут одновременно")}
            fk = {"class_id": (d["classes"], "name"), "subject_id": (d["subjects"], "name"),
                  "teacher_id": (d["teachers"], "full_name"), "room_id": (d["rooms"], "name")}
            st.caption("Деление на подгруппы (англ., информатика, худ. труд): две строки с разными учителями, "
                       "подгруппы «1 гр»/«2 гр» и одинаковый «ключ деления», например «англ».")
            # редактор (сохраняем вместе со скрытыми фильтром строками)
            df = pd.DataFrame(shown, columns=["id", "class_id", "subject_id", "teacher_id", "room_id",
                                              "hours_per_week", "subgroup", "split_key"])
            rev = {}
            for col, (target, lab) in fk.items():
                id2l, l2id = label_maps(target, lab)
                df[col] = df[col].map(lambda v: id2l.get(v) if v else None)
                rev[col] = l2id
            ed = st.data_editor(df, column_config={"id": None, **df_cfg}, num_rows="dynamic",
                                use_container_width=True, hide_index=True, key="ed_workloads")
            if st.button("💾 Сохранить нагрузку", type="primary"):
                out = ed.copy()
                for col, l2id in rev.items():
                    out[col] = out[col].map(lambda v: l2id.get(v) if isinstance(v, str) else None)
                recs = [r for r in out.to_dict("records") if r.get("class_id") and r.get("subject_id") and r.get("teacher_id")]
                for r in recs:
                    r["hours_per_week"] = db.clean(r.get("hours_per_week")) or 1
                S.replace("workloads", hidden + recs); toast(f"Сохранено строк: {len(recs)}"); st.rerun()

        st.subheader("Контроль часов")
        c1, c2 = st.columns(2)
        subj_d = {s["id"]: s["name"] for s in d["subjects"]}
        rows = []
        for c in cls_sorted:
            ws = [w for w in d["workloads"] if w["class_id"] == c["id"]]
            seen_split, h = set(), 0
            for w in ws:
                if w.get("split_key"):
                    if w["split_key"] in seen_split:
                        continue
                    seen_split.add(w["split_key"])
                h += int(w["hours_per_week"])
            mx = c.get("max_lessons_per_day") or DEFAULT_MAX_PER_DAY.get(int((c.get("grade") or 0)), 7)
            rows.append({"Класс": c["name"], "Часов/нед": h, "Вместимость": int(mx) * D,
                         "Статус": "✅" if h <= int(mx) * D else "❌ перегруз"})
        c1.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)
        th = {}
        for w in d["workloads"]:
            th[w["teacher_id"]] = th.get(w["teacher_id"], 0) + int(w["hours_per_week"])
        c2.dataframe(pd.DataFrame([{"Учитель": t["full_name"], "Часов/нед": th.get(t["id"], 0),
                                    "Ставок (16 ч)": round(th.get(t["id"], 0) / 16, 2)}
                                   for t in sorted(d["teachers"], key=lambda t: t["full_name"])]),
                     hide_index=True, use_container_width=True)

# ================================================================ 5. Автосоставление
elif page == PAGES[4]:
    st.header("⚙️ Автосоставление")
    st.markdown("Алгоритм гарантирует отсутствие накладок **учителей, классов и кабинетов**, соблюдает запреты, "
                "лимиты «уроков в день» и «предмет в день», убирает окна у классов, ставит трудные предметы на 2–4 урок "
                "и делает пик трудности во вторник–среду.")
    c1, c2, c3 = st.columns(3)
    tl = c1.slider("Время поиска, сек", 5, 300, 30, help="Больше времени → меньше окон у учителей")
    rs = c2.number_input("Перезапусков", 1, 5, 1)
    seed = c3.number_input("Seed (повторяемость)", 0, 10_000, 0)
    if st.button("🚀 Составить расписание", type="primary"):
        if not d["workloads"]:
            st.error("Нет нагрузки.")
        else:
            bar = st.progress(0.0, text="Расстановка…")
            res = solve(d, time_limit=float(tl), restarts=int(rs), seed=int(seed) or None,
                        progress=lambda f, c: bar.progress(min(f, 1.0), text=f"Поиск… штраф {c:.0f}"))
            bar.progress(1.0, text="Готово")
            st.session_state.result = res
    res = st.session_state.get("result")
    if res:
        if res["problems"]:
            st.error("Проблемы во входных данных:\n\n- " + "\n- ".join(dict.fromkeys(res["problems"])))
        c1, c2, c3 = st.columns(3)
        c1.metric("Уроков расставлено", res["events"])
        c2.metric("Жёстких нарушений", res["hard"])
        c3.metric("Штраф (меньше — лучше)", res["cost"])
        if res["hard"] == 0:
            st.success("Накладок нет: классы, учителя и кабинеты не пересекаются.")
        else:
            st.warning("Есть жёсткие нарушения — увеличьте время, ослабьте запреты или проверьте нагрузку.")
        v = pd.DataFrame(res["violations"], columns=["Тип", "Описание"])
        st.dataframe(v, hide_index=True, use_container_width=True)
        st.download_button("⬇️ Скачать расписание всей школы (Excel)", excel_io.export_schedule(d, res["lessons"]),
                           file_name="raspisanie_shkoly.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        name = st.text_input("Название версии", f"Расписание {datetime.now():%d.%m.%Y %H:%M}")
        if st.button("💾 Сохранить версию в базу"):
            try:
                vid = S.create_version(name, res["cost"], res["hard"], res["lessons"])
                st.session_state.version_id = vid
                toast("Версия сохранена — откройте раздел «Расписание»")
            except Exception as e:
                st.error(f"База отклонила сохранение (вероятно, есть накладки): {e}")

# ================================================================ 6. Расписание
elif page == PAGES[5]:
    st.header("📅 Расписание")
    versions = S.list_versions()
    if not versions:
        st.info("Сохранённых версий нет. Составьте расписание в разделе «Автосоставление».")
    else:
        vmap = {v["id"]: v for v in versions}
        default = st.session_state.get("version_id")
        ids = list(vmap)
        vid = st.selectbox("Версия", ids, index=ids.index(default) if default in ids else 0,
                           format_func=lambda i: f'{vmap[i]["name"]} · {vmap[i]["status"]} · нарушений: {vmap[i].get("hard_violations")}')
        lessons = S.get_lessons(vid)
        subj, teach, room, cls = name_funcs(d)
        c1, c2, c3 = st.columns(3)
        if c1.button("✅ Сделать активным"):
            S.set_status(vid, "active"); toast("Активное расписание обновлено"); st.rerun()
        if c2.button("🗑 Удалить версию"):
            S.delete_version(vid); toast("Удалено"); st.rerun()
        c3.download_button("⬇️ Вся школа в Excel", excel_io.export_schedule(d, lessons, vmap[vid]["name"]),
                           file_name="raspisanie_shkoly.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        conf, marks = find_conflicts(d, lessons)
        tcol = teacher_colors(d["teachers"])
        if conf:
            st.error(f"⚠ Найдено совпадений: {len(conf)} (выделены красным в таблицах)\n\n- " + "\n- ".join(conf))
        else:
            st.success("✅ Совпадений нет: учителя, кабинеты и классы не пересекаются.")
        with st.expander("🎨 Цвета учителей (каждый учитель и его предметы — свой цвет)"):
            color_legend(d, lessons, tcol)

        txt_c = lambda i: (f'{subj.get(lessons[i]["subject_id"])} · {teach.get(lessons[i]["teacher_id"])} · '
                           f'{room.get(lessons[i].get("room_id"), "-")}')
        txt_t = lambda i: (f'{cls.get(lessons[i]["class_id"])} · {subj.get(lessons[i]["subject_id"])} · '
                           f'{room.get(lessons[i].get("room_id"), "-")}')
        txt_r = lambda i: (f'{cls.get(lessons[i]["class_id"])} · {subj.get(lessons[i]["subject_id"])} · '
                           f'{teach.get(lessons[i]["teacher_id"])}')
        t1, t2, t3, t4, t5 = st.tabs(["Все классы", "По классам", "По учителям", "По кабинетам", "✏️ Ручная правка"])
        with t1:
            day = st.selectbox("День", list(range(D)), format_func=lambda i: DAY_NAMES[i])
            lessons_no = sorted({b["lesson_no"] for b in d["bells"]}) or list(range(1, 8))
            cs = sorted(d["classes"], key=lambda c: ((c.get("grade") or 0), c["name"]))
            cellmap = {}
            for i, x in enumerate(lessons):
                if int(x["day"]) == day:
                    cellmap.setdefault((int(x["lesson_no"]), cls.get(x["class_id"])), []).append(i)
            st.dataframe(styled_grid(lessons_no, [c["name"] for c in cs], cellmap,
                                     lambda i: f'{subj.get(lessons[i]["subject_id"])} ({teach.get(lessons[i]["teacher_id"])}, '
                                               f'{room.get(lessons[i].get("room_id"), "-")})', tcol, marks, lessons),
                         use_container_width=True, height=38 * (len(lessons_no) + 1))
        with t2:
            c = st.selectbox("Класс", sorted(d["classes"], key=lambda c: ((c.get("grade") or 0), c["name"])), format_func=lambda c: c["name"])
            st.dataframe(grid_for(lessons, D, "class_id", c["id"], txt_c, d["bells"], tcol, marks), use_container_width=True)
        with t3:
            t = st.selectbox("Учитель", sorted(d["teachers"], key=lambda t: t["full_name"]), format_func=lambda t: t["full_name"])
            st.markdown(f'<span style="background:#{tcol[t["id"]]};padding:3px 10px;border-radius:6px">'
                        f'{t["full_name"]}</span>', unsafe_allow_html=True)
            st.dataframe(grid_for(lessons, D, "teacher_id", t["id"], txt_t, d["bells"], tcol, marks), use_container_width=True)
        with t4:
            if d["rooms"]:
                r = st.selectbox("Кабинет", sorted(d["rooms"], key=lambda r: r["name"]), format_func=lambda r: r["name"])
                st.dataframe(grid_for(lessons, D, "room_id", r["id"], txt_r, d["bells"], tcol, marks), use_container_width=True)
        with t5:
            st.caption("Измените день, номер урока или кабинет. Перед сохранением приложение проверит накладки.")
            df = pd.DataFrame(lessons)
            if len(df):
                df["Класс"] = df["class_id"].map(cls); df["Предмет"] = df["subject_id"].map(subj)
                df["Учитель"] = df["teacher_id"].map(teach); df["Кабинет"] = df["room_id"].map(room)
                df["День"] = df["day"].map(lambda i: DAY_NAMES[int(i)])
                if "locked" not in df.columns:
                    df["locked"] = False
                df["locked"] = df["locked"].fillna(False).astype(bool)
                df = df.sort_values(["Класс", "day", "lesson_no"])
                view = df[["id", "Класс", "Предмет", "Учитель", "День", "lesson_no", "Кабинет", "locked"]]
                ed = st.data_editor(view, hide_index=True, use_container_width=True, key="manual",
                                    column_config={"id": None,
                                                   "Класс": st.column_config.TextColumn(disabled=True),
                                                   "Предмет": st.column_config.TextColumn(disabled=True),
                                                   "Учитель": st.column_config.TextColumn(disabled=True),
                                                   "День": st.column_config.SelectboxColumn(options=DAY_NAMES[:D]),
                                                   "lesson_no": st.column_config.NumberColumn("Урок", min_value=1, max_value=14),
                                                   "Кабинет": st.column_config.SelectboxColumn(options=sorted(room.values())),
                                                   "locked": st.column_config.CheckboxColumn("Закреплён")})
                if st.button("💾 Проверить и сохранить правки", type="primary"):
                    rid = {v: k for k, v in room.items()}
                    by_id = {l["id"]: dict(l) for l in lessons}
                    for _, r_ in ed.iterrows():
                        x = by_id[r_["id"]]
                        x["day"] = DAY_NAMES.index(r_["День"]); x["lesson_no"] = int(r_["lesson_no"])
                        x["room_id"] = rid.get(r_["Кабинет"]); x["locked"] = bool(r_["locked"])
                    new = list(by_id.values())
                    errs = check_lessons(d, new)
                    if errs:
                        st.error("Не сохранено, есть накладки:\n\n- " + "\n- ".join(errs))
                    else:
                        S.replace_lessons(vid, new); toast("Правки сохранены"); st.rerun()

# ================================================================ 7. Импорт / экспорт
elif page == PAGES[6]:
    st.header("💾 Импорт / экспорт")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("Демо-данные")
        st.caption("Школа 3–11 классов: 10 классов, 24 предмета, кабинеты, подгруппы, нагрузка по ТУП.")
        if st.button("Загрузить демо-школу (заменит текущие данные)"):
            db.import_bundle(S, demo_data.build()); toast("Демо загружено"); st.rerun()
        st.subheader("Резервная копия")
        st.download_button("⬇️ Скачать JSON", json.dumps(d, ensure_ascii=False, indent=1, default=str),
                           file_name="school_backup.json", mime="application/json")
        up = st.file_uploader("Восстановить из JSON", type="json")
        if up and st.button("Восстановить"):
            db.import_bundle(S, json.load(up)); toast("Восстановлено"); st.rerun()
    with c2:
        st.subheader("📥 Загрузка из Excel")
        st.markdown("1. Скачайте шаблон → 2. впишите классы, учителей, кабинеты, предметы и нагрузку "
                    "→ 3. загрузите файл обратно. В листе «Нагрузка» для каждого предмета выберите "
                    "**Общий** или **Подгруппы** и укажите учителя каждой подгруппы.")
        b1, b2 = st.columns(2)
        b1.download_button("⬇️ Пустой шаблон", excel_io.build_template({}), file_name="shablon_shkola.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        b2.download_button("⬇️ Шаблон с текущими данными", excel_io.build_template(d),
                           file_name="shablon_s_dannymi.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           help="Удобно, чтобы дополнить или исправить уже введённые списки")
        xl = st.file_uploader("Заполненный шаблон (.xlsx)", type="xlsx")
        imp_mode = st.radio("Режим", ["update", "replace"], horizontal=True,
                            format_func={"update": "Дополнить / обновить (по названию)",
                                         "replace": "Заменить списки целиком"}.get)
        if xl is not None:
            changes, errs, summ = excel_io.import_workbook(xl.getvalue(), d, imp_mode)
            st.markdown("**Что будет загружено:**\n\n- " + "\n- ".join(summ) if summ else "")
            if errs:
                st.warning("Замечания (эти строки будут пропущены):\n\n- " + "\n- ".join(errs))
            if changes and st.button("✅ Загрузить в базу", type="primary"):
                try:
                    for t in ["rooms", "subjects", "teachers", "classes", "workloads"]:
                        if t in changes:
                            S.replace(t, changes[t])
                    toast("Данные из Excel загружены"); st.rerun()
                except Exception as e:
                    msg = str(e)
                    if "groups_count" in msg:
                        msg += " — выполните в Supabase SQL: alter table classes add column if not exists groups_count int not null default 1;"
                    st.error(f"Ошибка загрузки: {msg}")
        st.subheader("Очистка")
        if st.checkbox("Я понимаю, что всё будет удалено") and st.button("🗑 Очистить все данные"):
            S.wipe(); toast("Данные удалены"); st.rerun()
    st.markdown("---")
    st.markdown("<div style='text-align:center'>👨‍💻 <b>Автор программы: Шайхимов А.А.</b></div>",
                unsafe_allow_html=True)
