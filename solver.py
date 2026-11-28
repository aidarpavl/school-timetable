"""
Автосоставление школьного расписания (Казахстан).

Чистый Python, без внешних зависимостей. Модель:
  * событие (event) = один урок класса; подгруппы с одинаковым split_key
    объединяются в одно событие с несколькими учителями/кабинетами;
  * переменные события: (день, номер урока) + кабинет для каждого участника;
  * жёсткие ограничения (штраф HARD): накладки учителя/кабинета/класса,
    запреты по времени, лимиты уроков в день, лимит предмета в день;
  * мягкие: окна у классов и учителей, равномерность по дням,
    трудные предметы на 2–4 уроках, пик трудности во вторник/среду.

Поиск: жадная расстановка (самые ограниченные первыми) +
имитация отжига с инкрементальным пересчётом штрафа.
"""
from __future__ import annotations

import math
import random
import time
from collections import Counter, defaultdict
from dataclasses import dataclass, field

DAY_NAMES = ["Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"]

HARD = 1000.0
W_CLASS_GAP = 60.0      # окно у класса (в КЗ школах окна у классов недопустимы)
W_LATE_START = 25.0     # класс начинает не с первого урока
W_DOUBLE_SPLIT = 8.0    # 2 урока предмета в день, но не подряд
W_BALANCE = 4.0         # неравномерность уроков по дням
W_TEACHER_GAP = 3.0     # окно у учителя
W_TEACHER_GAP_LIMIT = 40.0
W_HARD_POS = 2.0        # трудный предмет на 1-м или 6+ уроке
W_PROFILE = 0.6         # профиль трудности недели (пик вт/ср)

# Максимум уроков в день по умолчанию (по параллелям) — можно переопределить у класса
DEFAULT_MAX_PER_DAY = {0: 4, 1: 5, 2: 6, 3: 6, 4: 6, 5: 6, 6: 6, 7: 7, 8: 7, 9: 7, 10: 7, 11: 7, 12: 7}

# Желаемое распределение суммарной трудности по дням (пн..сб)
PROFILE = {5: [0.92, 1.08, 1.10, 1.00, 0.90],
           6: [0.92, 1.08, 1.10, 1.02, 0.98, 0.80]}


@dataclass
class Member:
    workload_id: str
    teacher_id: str
    subject_id: str
    rooms: list            # кандидаты кабинетов (может быть [None])
    split_key: str | None = None


@dataclass
class Event:
    idx: int
    class_id: str
    members: list
    difficulty: int
    domain: list = field(default_factory=list)   # допустимые (day, lesson_no)

    @property
    def subject_set(self):
        return {m.subject_id for m in self.members}


class Problem:
    def __init__(self, data: dict):
        s = data.get("settings") or {}
        self.days = int(s.get("days_per_week", 5))
        self.lessons_per_day = int(s.get("lessons_per_day", 7))
        self.hard_threshold = int(s.get("hard_threshold", 8))

        bells = sorted({int(b["lesson_no"]) for b in data.get("bells", [])})
        self.bell_lessons = bells or list(range(1, self.lessons_per_day + 1))

        self.classes = {c["id"]: c for c in data["classes"]}
        self.subjects = {x["id"]: x for x in data["subjects"]}
        self.teachers = {t["id"]: t for t in data["teachers"]}
        self.rooms = {r["id"]: r for r in data.get("rooms", [])}
        self.workloads = [w for w in data["workloads"] if int(w.get("hours_per_week") or 0) > 0]

        self.unavail = defaultdict(set)   # (type, id) -> {(day, lesson)}
        for u in data.get("unavailability", []):
            self.unavail[(u["entity_type"], u["entity_id"])].add((int(u["day"]), int(u["lesson_no"])))

        self.rooms_by_type = defaultdict(list)
        for r in self.rooms.values():
            self.rooms_by_type[(r.get("room_type") or "общий").strip().lower()].append(r["id"])

        self.problems: list[str] = []      # ошибки входных данных
        self._class_slots = {}
        self._build_events()

    # ---------- helpers ----------
    def class_lessons(self, cid):
        if cid in self._class_slots:
            return self._class_slots[cid]
        c = self.classes[cid]
        first = int(c.get("first_lesson") or 1)
        n = self.lessons_per_day
        allowed = [l for l in self.bell_lessons if first <= l < first + n]
        self._class_slots[cid] = allowed
        return allowed

    def class_max_per_day(self, cid):
        c = self.classes[cid]
        v = c.get("max_lessons_per_day")
        if v not in (None, "", 0) and not (isinstance(v, float) and math.isnan(v)):
            return int(v)
        return DEFAULT_MAX_PER_DAY.get(int(c.get("grade") or 7), 7)

    def teacher_max_per_day(self, tid):
        v = self.teachers.get(tid, {}).get("max_lessons_per_day")
        if v in (None, "", 0) or (isinstance(v, float) and math.isnan(v)):
            return None
        return int(v)

    def teacher_max_gaps(self, tid):
        v = self.teachers.get(tid, {}).get("max_gaps_per_day")
        if v is None or v == "" or (isinstance(v, float) and math.isnan(v)):
            return None
        return int(v)

    def _room_candidates(self, w, cls, subj):
        if w.get("room_id"):
            return [w["room_id"]]
        rt = (subj.get("room_type") or "").strip().lower()
        if rt and rt != "общий":
            cand = list(self.rooms_by_type.get(rt, []))
            if cand:
                return cand
            self.problems.append(f"Нет кабинета типа «{rt}» для предмета {subj['name']}")
        if cls.get("home_room_id") and not w.get("subgroup"):
            return [cls["home_room_id"]]
        cand = list(self.rooms_by_type.get("общий", []))
        students = cls.get("students") or 0
        try:
            students = int(students)
        except (TypeError, ValueError):
            students = 0
        if students:
            fit = [r for r in cand if not self.rooms[r].get("capacity") or int(self.rooms[r]["capacity"]) >= students]
            cand = fit or cand
        return cand or [None]

    def _build_events(self):
        # подгруппы, идущие одновременно
        groups = defaultdict(list)
        singles = []
        for w in self.workloads:
            if w["class_id"] not in self.classes:
                self.problems.append(f"Нагрузка {w['id']}: класс не найден"); continue
            if w["subject_id"] not in self.subjects:
                self.problems.append(f"Нагрузка {w['id']}: предмет не найден"); continue
            if w["teacher_id"] not in self.teachers:
                self.problems.append(f"Нагрузка {w['id']}: учитель не найден"); continue
            sk = w.get("split_key")
            if sk:
                groups[(w["class_id"], str(sk))].append(w)
            else:
                singles.append(w)

        self.events: list[Event] = []
        self.subj_hours = Counter()   # (class, subject) -> часов в неделю

        def mk_member(w):
            cls = self.classes[w["class_id"]]
            subj = self.subjects[w["subject_id"]]
            return Member(w["id"], w["teacher_id"], w["subject_id"],
                          self._room_candidates(w, cls, subj), w.get("split_key"))

        for w in singles:
            self.subj_hours[(w["class_id"], w["subject_id"])] += int(w["hours_per_week"])
            for _ in range(int(w["hours_per_week"])):
                m = mk_member(w)
                self._add_event(w["class_id"], [m])

        for (cid, sk), ws in groups.items():
            hours = [int(w["hours_per_week"]) for w in ws]
            common = min(hours)
            for w in ws:
                self.subj_hours[(cid, w["subject_id"])] = max(self.subj_hours[(cid, w["subject_id"])],
                                                              int(w["hours_per_week"]))
            for _ in range(common):
                self._add_event(cid, [mk_member(w) for w in ws])
            for w in ws:   # «хвосты», если у подгрупп разное число часов
                for _ in range(int(w["hours_per_week"]) - common):
                    self._add_event(cid, [mk_member(w)])

        # проверки ёмкости
        per_class = Counter(e.class_id for e in self.events)
        for cid, n in per_class.items():
            cap = min(self.class_max_per_day(cid), len(self.class_lessons(cid))) * self.days
            if n > cap:
                self.problems.append(
                    f"Класс {self.classes[cid]['name']}: {n} ч/нед больше, чем помещается ({cap})")
        # хватит ли дней для предмета с учётом лимита «в день»
        seen = set()
        for e in self.events:
            for sid in e.subject_set:
                key = (e.class_id, sid)
                if key in seen:
                    continue
                seen.add(key)
                days_ok = {d for d, _ in e.domain}
                cap = len(days_ok) * self.subj_max_per_day(e.class_id, sid)
                if self.subj_hours[key] > cap:
                    self.problems.append(
                        f"Класс {self.classes[e.class_id]['name']}: «{self.subjects[sid]['name']}» "
                        f"{self.subj_hours[key]} ч, а доступно только {len(days_ok)} дн. × "
                        f"{self.subj_max_per_day(e.class_id, sid)} — проверьте запреты учителя")
        per_teacher = Counter()
        for e in self.events:
            for m in e.members:
                per_teacher[m.teacher_id] += 1
        for tid, n in per_teacher.items():
            if n > self.days * len(self.bell_lessons):
                self.problems.append(f"Учитель {self.teachers[tid]['full_name']}: {n} ч/нед — больше, чем слотов")

    def _add_event(self, cid, members):
        diff = max(int(self.subjects[m.subject_id].get("difficulty") or 5) for m in members)
        e = Event(len(self.events), cid, members, diff)
        tids = [m.teacher_id for m in members]
        if len(tids) != len(set(tids)):
            self.problems.append(
                f"Класс {self.classes[cid]['name']}: один и тот же учитель у подгрупп, идущих одновременно "
                f"(split_key) — это невозможно, назначьте разных учителей")
        blocked = set(self.unavail.get(("class", cid), set()))
        for m in members:
            blocked |= self.unavail.get(("teacher", m.teacher_id), set())
        e.domain = [(d, l) for d in range(self.days) for l in self.class_lessons(cid) if (d, l) not in blocked]
        if not e.domain:
            self.problems.append(f"Класс {self.classes[cid]['name']}: у урока нет ни одного допустимого слота")
            e.domain = [(d, l) for d in range(self.days) for l in self.class_lessons(cid)]
        self.events.append(e)

    def subj_max_per_day(self, cid, sid):
        subj = self.subjects[sid]
        grade = int(self.classes[cid].get("grade") or 7)
        mx = int(subj.get("max_per_day") or 1)
        if grade <= 4:
            mx = 1        # сдвоенные уроки в начальной школе не допускаются (п.73 СП)
        need = math.ceil(self.subj_hours[(cid, sid)] / self.days)
        return max(mx, need)


class Solver:
    def __init__(self, prob: Problem, seed: int | None = None):
        self.p = prob
        self.rnd = random.Random(seed)
        self.slot = [None] * len(prob.events)
        self.room = [[None] * len(e.members) for e in prob.events]
        self.T = Counter(); self.R = Counter(); self.C = Counter()
        self.TD = defaultdict(Counter)     # (t,d) -> Counter(lesson)
        self.CD = defaultdict(dict)        # (c,d) -> {event_idx: lesson}
        self.CS = Counter()                # (c,s,d)
        self.class_events = defaultdict(list)
        for e in prob.events:
            self.class_events[e.class_id].append(e.idx)
        self.room_unavail = {rid: prob.unavail.get(("room", rid), set()) for rid in prob.rooms}

    # ---------- применение/снятие ----------
    def _place(self, i, slot, rooms):
        e = self.p.events[i]; d, l = slot
        self.slot[i] = slot; self.room[i] = list(rooms)
        self.C[(e.class_id, d, l)] += 1
        self.CD[(e.class_id, d)][i] = l
        for sid in e.subject_set:
            self.CS[(e.class_id, sid, d)] += 1
        for m, r in zip(e.members, rooms):
            self.T[(m.teacher_id, d, l)] += 1
            self.TD[(m.teacher_id, d)][l] += 1
            if r is not None:
                self.R[(r, d, l)] += 1

    def _remove(self, i):
        e = self.p.events[i]; d, l = self.slot[i]
        self.C[(e.class_id, d, l)] -= 1
        del self.CD[(e.class_id, d)][i]
        for sid in e.subject_set:
            self.CS[(e.class_id, sid, d)] -= 1
        for m, r in zip(e.members, self.room[i]):
            self.T[(m.teacher_id, d, l)] -= 1
            self.TD[(m.teacher_id, d)][l] -= 1
            if self.TD[(m.teacher_id, d)][l] == 0:
                del self.TD[(m.teacher_id, d)][l]
            if r is not None:
                self.R[(r, d, l)] -= 1
        self.slot[i] = None

    # ---------- штрафы ----------
    def _keys(self, i, slot, rooms):
        e = self.p.events[i]; d, l = slot
        ks = {("C", e.class_id, d, l), ("CD", e.class_id, d), ("CW", e.class_id)}
        for m, r in zip(e.members, rooms):
            ks.add(("T", m.teacher_id, d, l)); ks.add(("TD", m.teacher_id, d))
            ks.add(("CS", e.class_id, m.subject_id, d))
            if r is not None:
                ks.add(("R", r, d, l))
        return ks

    def _term(self, k):
        kind = k[0]
        if kind == "T":
            n = self.T[k[1:]]
            return HARD * max(0, n - 1)
        if kind == "C":
            n = self.C[k[1:]]
            return HARD * max(0, n - 1)
        if kind == "R":
            n = self.R[k[1:]]
            pen = HARD * max(0, n - 1)
            if n and (k[2], k[3]) in self.room_unavail.get(k[1], ()):
                pen += HARD * n
            return pen
        if kind == "CS":
            _, c, s, d = k
            n = self.CS[(c, s, d)]
            mx = self.p.subj_max_per_day(c, s)
            pen = HARD * max(0, n - mx)
            if n >= 2:   # два урока предмета — желательно подряд (сдвоенный)
                ls = sorted(self.CD_lessons_for_subject(c, s, d))
                if ls and ls[-1] - ls[0] + 1 > len(ls):
                    pen += W_DOUBLE_SPLIT
            return pen
        if kind == "TD":
            _, t, d = k
            cnt = self.TD.get((t, d))
            if not cnt:
                return 0.0
            ls = list(cnt.keys())
            n = sum(cnt.values())
            gaps = (max(ls) - min(ls) + 1) - len(ls)
            pen = W_TEACHER_GAP * gaps
            mg = self.p.teacher_max_gaps(t)
            if mg is not None and gaps > mg:
                pen += W_TEACHER_GAP_LIMIT * (gaps - mg)
            mx = self.p.teacher_max_per_day(t)
            if mx is not None and n > mx:
                pen += HARD * (n - mx)
            return pen
        if kind == "CD":
            _, c, d = k
            evs = self.CD.get((c, d))
            if not evs:
                return 0.0
            ls = set(evs.values())
            n = len(ls)
            allowed = self.p.class_lessons(c)
            first = allowed[0] if allowed else 1
            gaps = (max(ls) - min(ls) + 1) - n
            pen = W_CLASS_GAP * gaps + W_LATE_START * (min(ls) - first)
            mx = self.p.class_max_per_day(c)
            if len(evs) > mx:
                pen += HARD * (len(evs) - mx)
            thr = self.p.hard_threshold
            for i, l in evs.items():
                if self.p.events[i].difficulty >= thr:
                    pos = l - first + 1
                    if pos == 1 or pos >= 6:
                        pen += W_HARD_POS
            return pen
        if kind == "CW":
            c = k[1]
            D = self.p.days
            counts = [len(self.CD.get((c, d), {})) for d in range(D)]
            tot = sum(counts)
            if not tot:
                return 0.0
            avg = tot / D
            pen = W_BALANCE * sum((x - avg) ** 2 for x in counts)
            diffs = [sum(self.p.events[i].difficulty for i in self.CD.get((c, d), {})) for d in range(D)]
            sd = sum(diffs)
            prof = PROFILE.get(D, [1.0] * D)
            ps = sum(prof)
            pen += W_PROFILE * sum(abs(diffs[d] - sd * prof[d] / ps) for d in range(D))
            return pen
        return 0.0

    def CD_lessons_for_subject(self, c, s, d):
        out = []
        for i, l in self.CD.get((c, d), {}).items():
            if any(m.subject_id == s for m in self.p.events[i].members):
                out.append(l)
        return out

    def total_cost(self):
        keys = set()
        for i, sl in enumerate(self.slot):
            if sl is not None:
                keys |= self._keys(i, sl, self.room[i])
        return sum(self._term(k) for k in keys)

    # ---------- ходы ----------
    def _apply_moves(self, moves):
        """moves: [(i, slot, rooms)]. Возвращает (delta, undo)."""
        keys = set()
        for i, sl, rs in moves:
            keys |= self._keys(i, self.slot[i], self.room[i])
            keys |= self._keys(i, sl, rs)
        before = sum(self._term(k) for k in keys)
        undo = [(i, self.slot[i], list(self.room[i])) for i, _, _ in moves]
        for i, _, _ in moves:
            self._remove(i)
        for i, sl, rs in moves:
            self._place(i, sl, rs)
        after = sum(self._term(k) for k in keys)
        return after - before, undo

    def _undo(self, undo):
        for i, _, _ in undo:
            self._remove(i)
        for i, sl, rs in undo:
            self._place(i, sl, rs)

    def _best_rooms(self, i, slot):
        e = self.p.events[i]; d, l = slot
        chosen = []
        for m in e.members:
            cands = m.rooms
            free = [r for r in cands if r is None or
                    (self.R[(r, d, l)] == 0 and (d, l) not in self.room_unavail.get(r, ()) and r not in chosen)]
            chosen.append(self.rnd.choice(free) if free else self.rnd.choice(cands))
        return chosen

    # ---------- жадная расстановка ----------
    def greedy(self):
        order = sorted(range(len(self.p.events)),
                       key=lambda i: (len(self.p.events[i].domain), -len(self.p.events[i].members),
                                      -self.p.events[i].difficulty, self.rnd.random()))
        for i in order:
            e = self.p.events[i]
            best, best_cost = None, None
            dom = list(e.domain); self.rnd.shuffle(dom)
            for sl in dom:
                rs = self._best_rooms(i, sl)
                keys = self._keys(i, sl, rs)
                before = sum(self._term(k) for k in keys)
                self._place(i, sl, rs)
                after = sum(self._term(k) for k in keys)
                self._remove(i)
                c = after - before
                if best_cost is None or c < best_cost:
                    best, best_cost = (sl, rs), c
            self._place(i, *best)

    # ---------- отжиг ----------
    def anneal(self, time_limit=20.0, progress=None):
        n = len(self.p.events)
        if n == 0:
            return 0.0
        cost = self.total_cost()
        best_cost = cost
        best_state = (list(self.slot), [list(r) for r in self.room])
        t0 = time.time()
        T0, T1 = 30.0, 0.05
        it = 0
        while True:
            el = time.time() - t0
            if el > time_limit or best_cost == 0:
                break
            frac = el / time_limit
            temp = T0 * (T1 / T0) ** frac
            it += 1
            i = self.rnd.randrange(n)
            e = self.p.events[i]
            r = self.rnd.random()
            if r < 0.45:
                sl = self.rnd.choice(e.domain)
                moves = [(i, sl, self._best_rooms(i, sl))]
            elif r < 0.85:
                # обмен двух уроков одного класса
                j = self.rnd.choice(self.class_events[e.class_id])
                if j == i:
                    continue
                si, sj = self.slot[i], self.slot[j]
                if sj not in e.domain or si not in self.p.events[j].domain:
                    continue
                moves = [(i, sj, self._best_rooms(i, sj)), (j, si, self._best_rooms(j, si))]
            else:
                if all(len(m.rooms) <= 1 for m in e.members):
                    continue
                moves = [(i, self.slot[i], self._best_rooms(i, self.slot[i]))]
            delta, undo = self._apply_moves(moves)
            if delta <= 0 or self.rnd.random() < math.exp(-delta / temp):
                cost += delta
                if cost < best_cost - 1e-9:
                    best_cost = cost
                    best_state = (list(self.slot), [list(x) for x in self.room])
            else:
                self._undo(undo)
            if progress and it % 2000 == 0:
                progress(min(frac, 1.0), best_cost)
        # восстановить лучшее
        for i in range(n):
            if self.slot[i] is not None:
                self._remove(i)
        for i in range(n):
            self._place(i, best_state[0][i], best_state[1][i])
        self.iterations = it
        return self.total_cost()

    # ---------- отчёт ----------
    def violations(self):
        p = self.p
        out = []
        tname = lambda t: p.teachers[t].get("short") or p.teachers[t]["full_name"]
        cname = lambda c: p.classes[c]["name"]
        rname = lambda r: p.rooms[r]["name"] if r in p.rooms else str(r)
        dn = lambda d: DAY_NAMES[d]
        for (t, d, l), n in self.T.items():
            if n > 1:
                out.append(("Жёсткое", f"Учитель {tname(t)}: {n} урока одновременно — {dn(d)}, {l} урок"))
        for (c, d, l), n in self.C.items():
            if n > 1:
                out.append(("Жёсткое", f"Класс {cname(c)}: {n} урока одновременно — {dn(d)}, {l} урок"))
        for (r, d, l), n in self.R.items():
            if n > 1:
                out.append(("Жёсткое", f"Кабинет {rname(r)}: {n} урока одновременно — {dn(d)}, {l} урок"))
            if n and (d, l) in self.room_unavail.get(r, ()):
                out.append(("Жёсткое", f"Кабинет {rname(r)} запрещён — {dn(d)}, {l} урок"))
        for (c, s, d), n in self.CS.items():
            if n > p.subj_max_per_day(c, s):
                out.append(("Жёсткое", f"Класс {cname(c)}: «{p.subjects[s]['name']}» {n} раз(а) в {dn(d)}"))
        for (t, d), cnt in self.TD.items():
            mx = p.teacher_max_per_day(t)
            if mx is not None and sum(cnt.values()) > mx:
                out.append(("Жёсткое", f"Учитель {tname(t)}: {sum(cnt.values())} уроков в {dn(d)} (лимит {mx})"))
        for (c, d), evs in self.CD.items():
            if not evs:
                continue
            ls = set(evs.values())
            mx = p.class_max_per_day(c)
            if len(evs) > mx:
                out.append(("Жёсткое", f"Класс {cname(c)}: {len(evs)} уроков в {dn(d)} (норма {mx})"))
            gaps = (max(ls) - min(ls) + 1) - len(ls)
            if gaps:
                out.append(("Окно класса", f"Класс {cname(c)}: {gaps} окно(а) в {dn(d)}"))
            first = p.class_lessons(c)[0]
            if min(ls) > first:
                out.append(("Мягкое", f"Класс {cname(c)} начинает с {min(ls)} урока в {dn(d)}"))
        tg = 0
        for (t, d), cnt in self.TD.items():
            if cnt:
                ls = list(cnt.keys())
                tg += (max(ls) - min(ls) + 1) - len(ls)
        out.append(("Статистика", f"Всего окон у учителей: {tg}"))
        return out

    def repair_rooms(self):
        """Дочистка кабинетов: у каждого урока свой свободный кабинет, совпадений нет.
        Порядок поиска: кабинеты-кандидаты → того же типа → общие → любой свободный подходящий по местам."""
        if not self.p.rooms:
            return 0
        fixed = 0
        by_type = self.p.rooms_by_type
        for e in self.p.events:
            i = e.idx
            d, l = self.slot[i]
            rooms = list(self.room[i])
            changed = False
            for k, m in enumerate(e.members):
                r = rooms[k]
                bad = (r is None or self.R[(r, d, l)] > 1 or (d, l) in self.room_unavail.get(r, ())
                       or r in rooms[:k])
                if not bad:
                    continue
                cls = self.p.classes[e.class_id]
                try:
                    need = int(cls.get("students") or 0)
                except (TypeError, ValueError):
                    need = 0
                if m.split_key:
                    need = (need + 1) // 2
                rt = (self.p.subjects[m.subject_id].get("room_type") or "общий").strip().lower()
                tiers = [[x for x in m.rooms if x], by_type.get(rt, []), by_type.get("общий", []),
                         sorted(self.p.rooms, key=lambda x: int(self.p.rooms[x].get("capacity") or 999))]

                def free(x, own=r):
                    occ = self.R[(x, d, l)] - (1 if x == own else 0)
                    return (occ == 0 and (d, l) not in self.room_unavail.get(x, ()) and x not in rooms[:k]
                            and x not in rooms[k + 1:])

                def fits(x):
                    cap = self.p.rooms[x].get("capacity")
                    return not cap or not need or int(cap) >= need

                new = None
                for ti, tier in enumerate(tiers):
                    cand = [x for x in tier if free(x) and (ti < 2 or fits(x))]
                    if cand:
                        new = cand[0]
                        break
                if new is not None and new != r:
                    rooms[k] = new
                    changed = True
                    fixed += 1
            if changed:
                self._remove(i)
                self._place(i, (d, l), rooms)
        return fixed

    def hard_count(self):
        return sum(1 for kind, _ in self.violations() if kind == "Жёсткое")

    def result(self):
        rows = []
        for e in self.p.events:
            d, l = self.slot[e.idx]
            for m, r in zip(e.members, self.room[e.idx]):
                rows.append(dict(workload_id=m.workload_id, class_id=e.class_id, subject_id=m.subject_id,
                                 teacher_id=m.teacher_id, room_id=r, split_key=m.split_key, locked=False,
                                 day=d, lesson_no=l))
        return rows


def solve(data: dict, time_limit: float = 20.0, restarts: int = 1, seed: int | None = None, progress=None):
    """Главная функция. data: dict списков-словарей (как из базы).
    Возвращает dict(lessons, cost, hard, violations, problems)."""
    prob = Problem(data)
    best = None
    for k in range(max(1, restarts)):
        s = Solver(prob, None if seed is None else seed + k)
        s.greedy()
        cb = None
        if progress:
            cb = lambda f, c, k=k: progress((k + f) / restarts, c)
        cost = s.anneal(time_limit / max(1, restarts), cb)
        if best is None or cost < best[0]:
            best = (cost, s)
    cost, s = best
    s.repair_rooms()
    cost = s.total_cost()
    viol = s.violations()
    return dict(lessons=s.result(), cost=round(cost, 1),
                hard=sum(1 for v in viol if v[0] == "Жёсткое"),
                violations=viol, problems=prob.problems,
                events=len(prob.events))


def find_conflicts(data: dict, lessons: list):
    """Ищет совпадения в готовом расписании.
    Возвращает (messages, marks): marks[индекс урока] = список причин ('учитель', 'кабинет', 'класс')."""
    classes = {c["id"]: c["name"] for c in data["classes"]}
    teachers = {t["id"]: (t.get("short") or t["full_name"]) for t in data["teachers"]}
    rooms = {r["id"]: r["name"] for r in data.get("rooms", [])}
    subjects = {s["id"]: (s.get("short") or s["name"]) for s in data["subjects"]}
    by_t = defaultdict(list); by_r = defaultdict(list); by_c = defaultdict(list)
    for i, x in enumerate(lessons):
        k = (int(x["day"]), int(x["lesson_no"]))
        by_t[(x["teacher_id"],) + k].append(i)
        if x.get("room_id"):
            by_r[(x["room_id"],) + k].append(i)
        by_c[(x["class_id"],) + k].append(i)
    msgs, marks = [], defaultdict(list)

    def who(ix):
        return " / ".join(f'{classes.get(lessons[j]["class_id"], "?")} {subjects.get(lessons[j]["subject_id"], "?")}'
                          f' ({teachers.get(lessons[j]["teacher_id"], "?")})' for j in ix)

    for (t, d, l), ix in by_t.items():
        if len(ix) > 1:
            msgs.append(f"Учитель {teachers.get(t, t)}: совпадение — {DAY_NAMES[d]}, {l} урок: {who(ix)}")
            for j in ix:
                marks[j].append("учитель")
    for (r, d, l), ix in by_r.items():
        if len(ix) > 1:
            msgs.append(f"Кабинет {rooms.get(r, r)}: совпадение — {DAY_NAMES[d]}, {l} урок: {who(ix)}")
            for j in ix:
                marks[j].append("кабинет")
    for (c, d, l), ix in by_c.items():
        keys = {lessons[j].get("split_key") for j in ix}
        if len(ix) > 1 and (None in keys or len(keys) > 1):
            msgs.append(f"Класс {classes.get(c, c)}: совпадение — {DAY_NAMES[d]}, {l} урок: {who(ix)}")
            for j in ix:
                marks[j].append("класс")
    return msgs, dict(marks)


def check_lessons(data: dict, lessons: list) -> list:
    """Проверка готового/отредактированного вручную расписания на накладки (список сообщений)."""
    return find_conflicts(data, lessons)[0]
