"""Заполнение шаблона, размеченного llm_template: <имя>.tpl.docx + schema.json.

Никакого поиска пропусков — в шаблоне уже стоят {{ поля }}, docxtpl
подставляет значения. Здесь только форматирование значения по типу поля
и языку документа:
    date      «16» ноября 2026 г.   |  2026 yil «16» noyabr   (поле *_uz или locale=uz)
    checkbox  X / пробел            (в шаблоне «[{{ chk_x }}]»)
    phone     без +998, если в бланке уже стоит «+998 ___»
    bank.card 8600 1234 5678 9012
Нет значения — остаётся линия ________, чтобы дописать от руки.

    values = {"applicant.full_name": "...", "date_from": "2026-12-01", ...}
    fill("x.schema.json", values, "out.docx")  → {"filled": [...], "missing": [...]}

    python -m docfill.render_tpl x.schema.json values.json out.docx
"""

from __future__ import annotations

import io
import json
import re
import sys
from datetime import date, datetime
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docxtpl import DocxTemplate

_W_T = qn("w:t")
_PH = re.compile(r"\{\{\s*[A-Za-z_][\w.]*\s*\}\}")
_TAG_IF = re.compile(r"\{%-?\s*if\s+([A-Za-z_][\w.]*)\s*-?%\}.*?\{%-?\s*endif\s*-?%\}", re.S)
_TAG_NAME = re.compile(r"\{%-?\s*([A-Za-z_][\w.]*)\s*-?%\}")
_JUNK = re.compile(r"\{%.*?%\}|\{#.*?#\}")


def _clean_text(t: str) -> str:
    """Оставить только {{ имя }}; всё прочее, похожее на Jinja, обезвредить."""
    t = _TAG_IF.sub(lambda m: "{{ %s }}" % m.group(1), t)
    t = _TAG_NAME.sub(lambda m: "{{ %s }}" % m.group(1), t)
    t = _JUNK.sub("", t)
    keep = {}
    def hold(m):
        keep[f"\x00{len(keep)}\x00"] = m.group(0)
        return f"\x00{len(keep) - 1}\x00"
    t = _PH.sub(hold, t)
    t = t.replace("{{", "{ {").replace("}}", "} }").replace("{%", "{ %").replace("%}", "% }").replace("{#", "{ #")
    for k, v in keep.items():
        t = t.replace(k, v)
    return t


def _sanitized(tpl_path: Path) -> io.BytesIO:
    """Копия шаблона, в которой docxtpl увидит только наши {{ поля }}."""
    doc = Document(str(tpl_path))
    parts = [doc.element.body]
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header, s.even_page_footer):
            if not hf.is_linked_to_previous:
                parts.append(hf._element)
    for el in parts:
        for t in el.iter(_W_T):
            if t.text and ("{" in t.text or "}" in t.text):
                t.text = _clean_text(t.text)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

BLANK = "________________"

MONTHS_RU = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа",
             "сентября", "октября", "ноября", "декабря"]
MONTHS_UZ = ["yanvar", "fevral", "mart", "aprel", "may", "iyun", "iyul", "avgust",
             "sentabr", "oktabr", "noyabr", "dekabr"]


def _as_date(v) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = str(v).strip()
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def fmt_date(v, locale: str = "ru") -> str:
    d = _as_date(v)
    if d is None:
        return str(v)
    if locale == "uz":
        return f"{d.year} yil «{d.day:02d}» {MONTHS_UZ[d.month - 1]}"
    return f"«{d.day:02d}» {MONTHS_RU[d.month - 1]} {d.year} г."


def short_name(full: str) -> str:
    """«Иванов Иван Иванович» → «Иванов И.И.»"""
    parts = str(full).split()
    if len(parts) < 2:
        return str(full)
    return f"{parts[0]} {''.join(p[0] + '.' for p in parts[1:3])}"


def flatten(d: dict, prefix: str = "") -> dict:
    out = {}
    for k, v in d.items():
        key = f"{prefix}{k}"
        if isinstance(v, dict):
            out.update(flatten(v, key + "."))
        else:
            out[key] = v
    return out


def nest(flat: dict) -> dict:
    out: dict = {}
    for k, v in flat.items():
        cur = out
        parts = k.split(".")
        for p in parts[:-1]:
            nxt = cur.get(p)
            if not isinstance(nxt, dict):
                nxt = {}
                cur[p] = nxt
            cur = nxt
        cur[parts[-1]] = v
    return out


def _empty(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


def format_value(field: dict, v, locale: str) -> str:
    key, typ = field["key"], field.get("type", "text")
    loc = "uz" if key.endswith("_uz") or locale == "uz" else "ru"
    if typ == "checkbox":
        return "X" if v not in (None, False, "", 0, "0", "false", "no", "нет") else " "
    if typ == "date":
        return fmt_date(v, loc)
    s = str(v).strip()
    if typ == "phone" or key.endswith("phone"):
        if any("+998" in c for c in field.get("context", [])):
            s = re.sub(r"^\+?\s*998[\s-]*", "", s)
    if key == "bank.card":
        digits = re.sub(r"\D", "", s)
        if len(digits) == 16:
            s = " ".join(digits[i:i + 4] for i in range(0, 16, 4))
    return s


def missing(schema: dict, values: dict) -> list[dict]:
    """Обязательные поля без значения (кроме checkbox и today) — что спросить."""
    flat = _complete(flatten(values))
    return [f for f in schema["fields"]
            if f.get("required", True) and f.get("type") != "checkbox"
            and f["key"] != "today" and _empty(flat.get(f["key"]))]


def _complete(flat: dict, today: date | None = None) -> dict:
    flat = dict(flat)
    if _empty(flat.get("today")):
        flat["today"] = (today or date.today()).isoformat()
    if _empty(flat.get("applicant.short_name")) and not _empty(flat.get("applicant.full_name")):
        flat["applicant.short_name"] = short_name(flat["applicant.full_name"])
    return flat


def fill(schema, values: dict, out_path, today: date | None = None) -> dict:
    """schema — путь к schema.json или уже загруженный dict (тогда нужен
    schema['_dir'] или абсолютный template_file)."""
    if not isinstance(schema, dict):
        sp = Path(schema)
        schema = json.loads(sp.read_text(encoding="utf-8"))
        schema["_dir"] = str(sp.parent)
    tpl_path = Path(schema.get("_dir", ".")) / schema["template_file"]
    locale = (schema.get("locale") or "ru").split("+")[0]

    flat = _complete(flatten(values), today)
    ctx, filled, empty = {}, [], []
    for f in schema["fields"]:
        v = flat.get(f["key"])
        if _empty(v) and f.get("type") != "checkbox":
            ctx[f["key"]] = BLANK
            empty.append(f["key"])
        else:
            ctx[f["key"]] = format_value(f, v, locale)
            filled.append(f["key"])

    tpl = DocxTemplate(_sanitized(tpl_path))
    tpl.render(nest(ctx), autoescape=True)
    tpl.save(str(out_path))
    return {"filled": filled, "missing": empty}


def main():
    if len(sys.argv) != 4:
        print("python -m docfill.render_tpl x.schema.json values.json out.docx")
        raise SystemExit(2)
    values = json.loads(Path(sys.argv[2]).read_text(encoding="utf-8"))
    r = fill(sys.argv[1], values, sys.argv[3])
    print(f"заполнено: {len(r['filled'])}, пусто: {r['missing']}")


if __name__ == "__main__":
    main()
