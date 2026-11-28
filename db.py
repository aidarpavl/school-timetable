"""Слой хранения: Supabase (основной) или локальный JSON (если ключи не заданы)."""
from __future__ import annotations

import json
import math
import os
import uuid
from datetime import datetime, timezone

TABLES = ["rooms", "classes", "subjects", "teachers", "bells", "unavailability", "workloads"]
DEFAULT_SETTINGS = dict(id=1, school_name="Школа", academic_year="2026-2027",
                        days_per_week=5, lessons_per_day=7, hard_threshold=8)


def clean(v):
    if v is None:
        return None
    if isinstance(v, float) and math.isnan(v):
        return None
    if hasattr(v, "item"):          # numpy-типы
        try:
            v = v.item()
        except Exception:
            pass
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str) and v.strip() == "":
        return None
    return v


def clean_rows(rows):
    out = []
    for r in rows:
        r = {k: clean(v) for k, v in r.items()}
        if not r.get("id"):
            r["id"] = str(uuid.uuid4())
        out.append(r)
    return out


class LocalStore:
    kind = "local"

    def __init__(self, path="data/local_db.json"):
        self.path = path
        os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                self.db = json.load(f)
        else:
            self.db = {}
        self.db.setdefault("settings", dict(DEFAULT_SETTINGS))
        for t in TABLES + ["schedule_versions", "lessons"]:
            self.db.setdefault(t, [])

    def _flush(self):
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump(self.db, f, ensure_ascii=False, indent=1)

    def get_settings(self):
        return dict(DEFAULT_SETTINGS, **self.db["settings"])

    def save_settings(self, s):
        self.db["settings"] = {**DEFAULT_SETTINGS, **{k: clean(v) for k, v in s.items()}, "id": 1}
        self._flush()

    def get(self, table):
        return list(self.db.get(table, []))

    def replace(self, table, rows):
        rows = clean_rows(rows)
        self.db[table] = rows
        self._cascade()
        self._flush()

    def _cascade(self):
        ids = {t: {r["id"] for r in self.db[t]} for t in ["rooms", "classes", "subjects", "teachers"]}
        self.db["workloads"] = [w for w in self.db["workloads"]
                                if w["class_id"] in ids["classes"] and w["subject_id"] in ids["subjects"]
                                and w["teacher_id"] in ids["teachers"]]
        for w in self.db["workloads"]:
            if w.get("room_id") and w["room_id"] not in ids["rooms"]:
                w["room_id"] = None
        ent = {"teacher": ids["teachers"], "class": ids["classes"], "room": ids["rooms"]}
        self.db["unavailability"] = [u for u in self.db["unavailability"] if u["entity_id"] in ent[u["entity_type"]]]

    def load_all(self):
        d = {t: self.get(t) for t in TABLES}
        d["settings"] = self.get_settings()
        return d

    # --- версии расписания ---
    def list_versions(self):
        return sorted(self.db["schedule_versions"], key=lambda v: v["created_at"], reverse=True)

    def create_version(self, name, score, hard, lessons):
        vid = str(uuid.uuid4())
        self.db["schedule_versions"].append(dict(id=vid, name=name, status="draft", score=score,
                                                 hard_violations=hard,
                                                 created_at=datetime.now(timezone.utc).isoformat()))
        for x in clean_rows([dict(l, id=None, version_id=vid) for l in lessons]):
            self.db["lessons"].append(x)
        self._flush()
        return vid

    def get_lessons(self, vid):
        return [l for l in self.db["lessons"] if l["version_id"] == vid]

    def replace_lessons(self, vid, lessons):
        self.db["lessons"] = [l for l in self.db["lessons"] if l["version_id"] != vid]
        self.db["lessons"] += clean_rows([dict(l, version_id=vid) for l in lessons])
        self._flush()

    def set_status(self, vid, status):
        for v in self.db["schedule_versions"]:
            if status == "active" and v["status"] == "active":
                v["status"] = "archived"
            if v["id"] == vid:
                v["status"] = status
        self._flush()

    def delete_version(self, vid):
        self.db["schedule_versions"] = [v for v in self.db["schedule_versions"] if v["id"] != vid]
        self.db["lessons"] = [l for l in self.db["lessons"] if l["version_id"] != vid]
        self._flush()

    def wipe(self):
        self.db = {"settings": dict(DEFAULT_SETTINGS)}
        for t in TABLES + ["schedule_versions", "lessons"]:
            self.db[t] = []
        self._flush()


class SupabaseStore:
    kind = "supabase"
    CHUNK = 500

    def __init__(self, url, key):
        from supabase import create_client
        self.c = create_client(url, key)

    def _all(self, table, **eq):
        out, start = [], 0
        while True:
            q = self.c.table(table).select("*")
            for k, v in eq.items():
                q = q.eq(k, v)
            data = q.range(start, start + 999).execute().data
            out += data
            if len(data) < 1000:
                return out
            start += 1000

    def get_settings(self):
        rows = self.c.table("settings").select("*").eq("id", 1).execute().data
        return dict(DEFAULT_SETTINGS, **(rows[0] if rows else {}))

    def save_settings(self, s):
        row = {k: clean(v) for k, v in s.items() if k in DEFAULT_SETTINGS}
        row["id"] = 1
        self.c.table("settings").upsert(row).execute()

    def get(self, table):
        rows = self._all(table)
        if table == "bells":
            for b in rows:   # '08:00:00' -> '08:00'
                for k in ("start_time", "end_time"):
                    if b.get(k):
                        b[k] = str(b[k])[:5]
        return rows

    def replace(self, table, rows):
        rows = clean_rows(rows)
        old = {r["id"] for r in self._all(table)}
        new = {r["id"] for r in rows}
        gone = list(old - new)
        for i in range(0, len(gone), self.CHUNK):
            self.c.table(table).delete().in_("id", gone[i:i + self.CHUNK]).execute()
        for i in range(0, len(rows), self.CHUNK):
            self.c.table(table).upsert(rows[i:i + self.CHUNK]).execute()

    def load_all(self):
        d = {t: self.get(t) for t in TABLES}
        d["settings"] = self.get_settings()
        return d

    def list_versions(self):
        return self.c.table("schedule_versions").select("*").order("created_at", desc=True).execute().data

    def create_version(self, name, score, hard, lessons):
        v = self.c.table("schedule_versions").insert(
            dict(name=name, score=score, hard_violations=hard)).execute().data[0]
        rows = clean_rows([dict(l, id=None, version_id=v["id"]) for l in lessons])
        try:
            for i in range(0, len(rows), self.CHUNK):
                self.c.table("lessons").insert(rows[i:i + self.CHUNK]).execute()
        except Exception:
            self.delete_version(v["id"])
            raise
        return v["id"]

    def get_lessons(self, vid):
        return self._all("lessons", version_id=vid)

    def replace_lessons(self, vid, lessons):
        self.c.table("lessons").delete().eq("version_id", vid).execute()
        rows = clean_rows([dict(l, version_id=vid) for l in lessons])
        for i in range(0, len(rows), self.CHUNK):
            self.c.table("lessons").insert(rows[i:i + self.CHUNK]).execute()

    def set_status(self, vid, status):
        if status == "active":
            self.c.table("schedule_versions").update({"status": "archived"}).eq("status", "active").execute()
        self.c.table("schedule_versions").update({"status": status}).eq("id", vid).execute()

    def delete_version(self, vid):
        self.c.table("schedule_versions").delete().eq("id", vid).execute()

    def wipe(self):
        for t in ["lessons", "schedule_versions", "workloads", "unavailability", "classes",
                  "subjects", "teachers", "rooms", "bells"]:
            self.c.table(t).delete().neq("id", "00000000-0000-0000-0000-000000000000").execute()


def get_store(secrets=None):
    """Supabase, если заданы ключи (st.secrets или переменные окружения), иначе локальный JSON."""
    url = key = None
    try:
        if secrets is not None and "supabase" in secrets:
            url = secrets["supabase"].get("url")
            key = secrets["supabase"].get("key")
    except Exception:
        pass
    url = url or os.getenv("SUPABASE_URL")
    key = key or os.getenv("SUPABASE_KEY")
    if url and key:
        return SupabaseStore(url, key)
    return LocalStore()


def import_bundle(store, data: dict):
    """Загрузить полный набор данных (демо или резервную копию). Порядок важен из-за внешних ключей."""
    store.save_settings(data.get("settings") or DEFAULT_SETTINGS)
    for t in ["rooms", "classes", "subjects", "teachers", "bells", "unavailability", "workloads"]:
        store.replace(t, data.get(t, []))
