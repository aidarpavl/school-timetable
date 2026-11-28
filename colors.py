"""Цвета учителей: у каждого учителя свой цвет во всех таблицах расписания."""
from __future__ import annotations

import colorsys
import re

CONFLICT_FILL = "FF4D4D"   # красный — совпадение
CONFLICT_TEXT = "⚠ СОВПАДЕНИЕ"

# Ручная палитра хорошо различимых пастельных цветов (первые 24 учителя)
_BASE = ["FFD6A5", "CAFFBF", "9BF6FF", "BDB2FF", "FFC6FF", "FDFFB6", "A0C4FF", "D9ED92",
         "B5EAD7", "E2C2FF", "FFE5B4", "C7F9CC", "D0F4DE", "FCF6BD", "E4C1F9", "A9DEF9",
         "F1C0E8", "CFBAF0", "B9FBC0", "FBF8CC", "98F5E1", "FDE4CF", "90DBF4", "C9E4DE"]


def _gen(i: int) -> str:
    """Дополнительные цвета: золотое сечение по оттенку, светлые тона (текст читается)."""
    h = (i * 0.618033988749895) % 1.0
    l = 0.80 + 0.06 * ((i // 7) % 2)
    s = 0.55 + 0.2 * ((i // 3) % 2)
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return f"{int(r * 255):02X}{int(g * 255):02X}{int(b * 255):02X}"


def norm_hex(v) -> str | None:
    if not v or not isinstance(v, str):
        return None
    v = v.strip().lstrip("#").upper()
    return v if re.fullmatch(r"[0-9A-F]{6}", v) else None


def teacher_colors(teachers: list) -> dict:
    """{teacher_id: 'RRGGBB'}. Учитываются цвета, заданные вручную (поле color); остальным — автоматически,
    без повторов. Порядок — по ФИО, поэтому цвет учителя не меняется от запуска к запуску."""
    out, used = {}, set()
    for t in teachers:
        c = norm_hex(t.get("color"))
        if c:
            out[t["id"]] = c
            used.add(c)
    palette = [c for c in _BASE if c not in used]
    i = 0
    for t in sorted(teachers, key=lambda t: t.get("full_name") or ""):
        if t["id"] in out:
            continue
        if palette:
            c = palette.pop(0)
        else:
            c = _gen(i); i += 1
            while c in used:
                c = _gen(i); i += 1
        out[t["id"]] = c
        used.add(c)
    return out
