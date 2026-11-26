"""Сотрудники клиента из Excel/CSV.

Колонки распознаются по заголовку (ru/uz/en, регистр не важен):
  ФИО / F.I.Sh. / full_name · Отдел / Bo'lim / department · Должность / Lavozim / position
  · Email · Телефон / phone · Табельный / id · Руководитель / manager (ФИО)
Хранится в people.json клиента. Компания и директор — из profile.json.
"""

from __future__ import annotations

import csv
import io
import json
import re
from pathlib import Path

COLS = {
    "full_name": ("фио", "ф.и.о", "f.i.sh", "fish", "full_name", "name", "сотрудник", "xodim", "ism"),
    "department": ("отдел", "подразделение", "bo'lim", "bo‘lim", "bolim", "department", "dept"),
    "position": ("должность", "lavozim", "position", "title"),
    "email": ("email", "e-mail", "почта", "pochta"),
    "phone": ("телефон", "phone", "tel"),
    "id": ("табельный", "id", "tabel", "№", "номер"),
    "manager": ("руководитель", "rahbar", "manager", "начальник"),
}


def _col(header: str) -> str | None:
    h = header.strip().lower()
    for key, names in COLS.items():
        if any(h == n or h.startswith(n) for n in names):
            return key
    return None


def parse(data: bytes, filename: str) -> list[dict]:
    if filename.lower().endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        rows = [["" if v is None else str(v) for v in r] for r in wb.active.iter_rows(values_only=True)]
    else:
        text = data.decode("utf-8-sig", errors="replace")
        dialect = csv.Sniffer().sniff(text[:2000], delimiters=",;\t") if text.strip() else csv.excel
        rows = list(csv.reader(io.StringIO(text), dialect))
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return []
    mapping = {i: _col(h) for i, h in enumerate(rows[0])}
    if "full_name" not in mapping.values():
        raise ValueError("Не найдена колонка ФИО (F.I.Sh. / full_name)")
    people = []
    for r in rows[1:]:
        p = {k: r[i].strip() for i, k in mapping.items() if k and i < len(r) and r[i].strip()}
        if p.get("full_name"):
            people.append(p)
    return people


def save(path: Path, people: list[dict]) -> None:
    path.write_text(json.dumps(people, ensure_ascii=False, indent=1), encoding="utf-8")


def load(path: Path) -> list[dict]:
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else []


def find(people: list[dict], query: str) -> list[dict]:
    """По id, email или части ФИО (без учёта регистра и порядка слов)."""
    q = (query or "").strip().lower()
    if not q:
        return []
    exact = [p for p in people if q in (p.get("id", "").lower(), p.get("email", "").lower())]
    if exact:
        return exact
    words = [w for w in re.split(r"\s+", q) if w]
    return [p for p in people if all(w in p.get("full_name", "").lower() for w in words)]


def values(people_file: Path, profile_file: Path, applicant_id: str | None) -> dict[str, str]:
    """Плоские значения для шаблона: applicant.*, manager.*, company.*, director.*"""
    people = load(people_file)
    profile = json.loads(profile_file.read_text(encoding="utf-8")) if profile_file.exists() else {}
    hit = find(people, applicant_id)[:1] if applicant_id else []
    p = hit[0] if hit else {}
    out: dict[str, str] = {}
    for k in ("full_name", "department", "position", "email", "phone"):
        if p.get(k):
            out[f"applicant.{k}"] = p[k]
    if p.get("id"):
        out["applicant.employee_id"] = p["id"]
    if p.get("manager"):
        m = (find(people, p["manager"])[:1] or [{}])[0]
        out["manager.full_name"] = m.get("full_name", p["manager"])
        if m.get("position"):
            out["manager.position"] = m["position"]
    for sect in ("company", "director"):
        for k, v in (profile.get(sect) or {}).items():
            if isinstance(v, str) and v:
                out[f"{sect}.{k}"] = v
    return out
