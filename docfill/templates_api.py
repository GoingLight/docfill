"""Шаблоны клиента: загрузка, разбор LLM (llm_template), правка схемы, заполнение (render_tpl).

Файлы клиента: DOCFILL_DATA/clients/<id>/templates/
    <имя>.docx  <имя>.tpl.docx  <имя>.schema.json  _status.json  _settings.json

  POST   /v2/templates                 — загрузить .docx (несколько), разбор в фоне
  GET    /v2/templates                 — список со статусами
  GET    /v2/templates/{name}          — схема + HTML-превью с подсвеченными полями
  PUT    /v2/templates/{name}/schema   — правка полей (ключ, тип, откуда, обяз., выкл.) и подтверждение
  POST   /v2/templates/{name}/rebuild  — разобрать заново
  DELETE /v2/templates/{name}
  POST   /v2/fill {text, applicant_id|applicant, template?, answers?} → ok | ask | choose
  GET/PUT /v2/settings                 — {"external_ai": bool}: разрешил ли клиент внешний AI для разбора
Перед отправкой в любую модель ФИО, организации, номера, email и телефоны
в тексте бланка заменяются метками (llm_template.Masker).
"""

from __future__ import annotations

import base64
import html
import json
import logging
import re
import tempfile
import threading
from datetime import date
from pathlib import Path

from docx import Document
from fastapi import APIRouter, BackgroundTasks, Depends, File, Header, HTTPException, UploadFile, status
from fastapi.responses import FileResponse
from pydantic import BaseModel

from docfill import config, llm, render_tpl, tenants
from docfill import people as ppl
from docfill.ingest import llm_template as lt

log = logging.getLogger("docfill.v2")
router = APIRouter()
_lock = threading.Lock()


# ---------- клиент и хранилище ----------

def client_of(x_api_key: str | None = Header(default=None)) -> tenants.Client:
    c = tenants.by_key(x_api_key or "")
    if c is None:
        raise HTTPException(status.HTTP_401_UNAUTHORIZED, "Неверный X-Api-Key")
    return c


def _dir(c: tenants.Client) -> Path:
    d = c.dir / "templates"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _stem(name: str) -> str:
    return Path(name).stem


def _name(name: str) -> str:
    """Имя шаблона из URL: только имя файла, без путей."""
    if not name or name != Path(name).name or name.startswith(".") or not name.lower().endswith(".docx"):
        raise HTTPException(400, "Недопустимое имя шаблона")
    return name


def _schema_path(c, name) -> Path:
    return _dir(c) / f"{_stem(name)}.schema.json"


def _load_schema(c, name) -> dict | None:
    p = _schema_path(c, name)
    if not p.exists():
        return None
    s = json.loads(p.read_text(encoding="utf-8"))
    s["_dir"] = str(_dir(c))
    return s


def _save_schema(c, name, s: dict) -> None:
    s = {k: v for k, v in s.items() if k != "_dir"}
    _schema_path(c, name).write_text(json.dumps(s, ensure_ascii=False, indent=2), encoding="utf-8")


def _statuses(c) -> dict:
    p = _dir(c) / "_status.json"
    return json.loads(p.read_text(encoding="utf-8")) if p.exists() else {}


def _set_status(c, name: str, st: str | None, detail: str = "") -> None:
    with _lock:
        all_ = _statuses(c)
        if st is None:
            all_.pop(name, None)
        else:
            all_[name] = {"status": st, "detail": detail}
        (_dir(c) / "_status.json").write_text(json.dumps(all_, ensure_ascii=False, indent=1), encoding="utf-8")


_SAFE = re.compile(r"[^\w .()\-Ѐ-ӿ‘’'ʻ]+")


def _safe(name: str) -> str:
    name = _SAFE.sub("_", Path(name).name).strip() or "template.docx"
    return name if name.lower().endswith(".docx") else name + ".docx"


# ---------- настройки клиента ----------

def _settings(c) -> dict:
    p = _dir(c) / "_settings.json"
    return {"external_ai": False, **(json.loads(p.read_text(encoding="utf-8")) if p.exists() else {})}


class SettingsIn(BaseModel):
    external_ai: bool


@router.get("/v2/settings")
def get_settings(c=Depends(client_of)) -> dict:
    return {**_settings(c), "external_model": lt.ingest_model() if lt._ienv("LLM_TOKEN") else None,
            "local_model": config.env("LLM_MODEL")}


@router.put("/v2/settings")
def put_settings(body: SettingsIn, c=Depends(client_of)) -> dict:
    s = {**_settings(c), "external_ai": body.external_ai}
    (_dir(c) / "_settings.json").write_text(json.dumps(s), encoding="utf-8")
    return s


# ---------- разбор ----------

def _build(c: tenants.Client, name: str) -> None:
    _set_status(c, name, "indexing")
    try:
        complete = lt.ingest_complete if _settings(c)["external_ai"] else llm.complete
        s = lt.build(_dir(c) / name, complete=complete, out_dir=_dir(c))
        if not s["fields"]:
            _set_status(c, name, "not_a_template", "в документе нет мест для заполнения")
            return
        st = s["stats"]
        _set_status(c, name, "ready",
                    f"{len(s['fields'])} полей, {st['seconds']} c, {st.get('model') or ''}, скрыто: {st.get('masked', 0)}"
                    + (f", не встало правок: {st['edits_failed']}" if st["edits_failed"] else ""))
    except Exception as e:
        log.exception("разбор %s", name)
        _set_status(c, name, "error", f"{type(e).__name__}: {e}"[:300])


@router.post("/v2/templates")
async def upload(bg: BackgroundTasks, files: list[UploadFile] = File(...), c=Depends(client_of)) -> dict:
    ok, bad = [], []
    for f in files:
        name = _safe(f.filename or "")
        if not (f.filename or "").lower().endswith(".docx") or name.endswith(".tpl.docx"):
            bad.append({"file": f.filename, "reason": "нужен .docx"})
            continue
        data = await f.read(config.MAX_UPLOAD_MB * 1024 * 1024 + 1)
        if len(data) > config.MAX_UPLOAD_MB * 1024 * 1024:
            bad.append({"file": f.filename, "reason": f"больше {config.MAX_UPLOAD_MB} МБ"})
            continue
        if not data.startswith(b"PK"):
            bad.append({"file": f.filename, "reason": "не похоже на .docx"})
            continue
        (_dir(c) / name).write_bytes(data)
        _set_status(c, name, "queued")
        bg.add_task(_build, c, name)
        ok.append(name)
    return {"accepted": ok, "rejected": bad}


def _brief(c, name: str, st: dict) -> dict:
    s = _load_schema(c, name) if st.get("status") == "ready" else None
    out = {"name": name, **st}
    if s:
        out.update({"title": s.get("title"), "summary": s.get("summary"), "locale": s.get("locale"),
                    "confirmed": s.get("confirmed", False), "fields": len(s["fields"]),
                    "unknown": [f["key"] for f in s["fields"] if not f.get("known")]})
    return out


@router.get("/v2/templates")
def list_templates(c=Depends(client_of)) -> list[dict]:
    sts = _statuses(c)
    return [_brief(c, n, sts[n]) for n in sorted(sts)]


# ---------- превью ----------

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _p_html(p) -> str:
    t = html.escape(lt.para_text(p)).replace(" ↵ ", "<br>")
    return lt.NAME_RE.sub(lambda m: f'<span class="f" data-key="{m.group(1)}">{m.group(1)}</span>', t) or "&nbsp;"


def preview_html(tpl_path: Path) -> str:
    """Документ в простой HTML: абзацы и таблицы, поля — <span class=f>."""
    doc = Document(str(tpl_path))
    out = []
    for el in doc.element.body:
        if el.tag == W + "p":
            out.append(f"<p>{_p_html(el)}</p>")
        elif el.tag == W + "tbl":
            rows = []
            for tr in el.iter(W + "tr"):
                cells = []
                for tc in tr.findall(W + "tc"):
                    cells.append("<td>" + "".join(f"<div>{_p_html(p)}</div>" for p in tc.findall(W + "p")) + "</td>")
                rows.append("<tr>" + "".join(cells) + "</tr>")
            out.append("<table>" + "".join(rows) + "</table>")
    return "\n".join(out)


@router.get("/v2/templates/{name}")
def get_template(name: str, c=Depends(client_of)) -> dict:
    name = _name(name)
    s = _load_schema(c, name)
    if s is None:
        raise HTTPException(404, "Шаблон не разобран")
    s.pop("_dir", None)
    return {"name": name, "schema": s, "html": preview_html(_dir(c) / s["template_file"]),
            "keys": lt.KEYS}


class FieldEdit(BaseModel):
    key: str                      # текущий ключ
    new_key: str | None = None    # переименовать
    type: str | None = None
    source: str | None = None
    required: bool | None = None
    enabled: bool = True          # False — убрать поле, вернуть линию


class SchemaEdit(BaseModel):
    title: str | None = None
    fields: list[FieldEdit] = []
    confirm: bool = False


def _replace_placeholders(doc, fn) -> None:
    for _part, p in lt.all_paragraphs(doc):
        for t in p.iter(lt.W_T):
            if t.text and "{{" in t.text:
                t.text = lt.NAME_RE.sub(fn, t.text)


@router.put("/v2/templates/{name}/schema")
def put_schema(name: str, body: SchemaEdit, c=Depends(client_of)) -> dict:
    name = _name(name)
    s = _load_schema(c, name)
    if s is None:
        raise HTTPException(404, "Шаблон не разобран")
    by_key = {f["key"]: f for f in s["fields"]}
    rename, drop = {}, set()
    for e in body.fields:
        f = by_key.get(e.key)
        if f is None:
            continue
        if not e.enabled:
            drop.add(e.key)
            continue
        nk = lt._clean_name(e.new_key) if e.new_key else e.key
        if nk != e.key:
            rename[e.key] = nk  # если nk уже есть — поля сливаются: одно значение в двух местах
        for attr in ("type", "source", "required"):
            v = getattr(e, attr)
            if v is not None:
                f[attr] = v
    if rename or drop:
        tpl = _dir(c) / s["template_file"]
        doc = Document(str(tpl))
        _replace_placeholders(doc, lambda m: "________________" if m.group(1) in drop
                              else "{{ %s }}" % rename.get(m.group(1), m.group(1)))
        doc.save(str(tpl))
        fields, seen = [], set()
        for f in s["fields"]:
            if f["key"] in drop:
                continue
            k = rename.get(f["key"], f["key"])
            if k in seen:
                continue
            seen.add(k)
            f = {**f, "key": k, "known": k in lt.KEYS}
            if k in lt.KEYS:
                f["description"] = lt.KEYS[k]
            fields.append(f)
        s["fields"] = fields
    if body.title:
        s["title"] = body.title
    if body.confirm:
        s["confirmed"] = True
    _save_schema(c, name, s)
    return {"ok": True, "fields": len(s["fields"]), "confirmed": s.get("confirmed", False)}


@router.post("/v2/templates/{name}/rebuild")
def rebuild(name: str, bg: BackgroundTasks, c=Depends(client_of)) -> dict:
    name = _name(name)
    if not (_dir(c) / name).exists():
        raise HTTPException(404, "Нет такого шаблона")
    _set_status(c, name, "queued")
    bg.add_task(_build, c, name)
    return {"ok": True}


@router.delete("/v2/templates/{name}")
def delete(name: str, c=Depends(client_of)) -> dict:
    name = _name(name)
    stem = _stem(name)
    for p in (_dir(c) / name, _dir(c) / f"{stem}.tpl.docx", _dir(c) / f"{stem}.schema.json"):
        p.unlink(missing_ok=True)
    _set_status(c, name, None)
    return {"ok": True}


# ---------- заполнение ----------

PICK = """You pick which document template the user wants.
Templates (name: title — summary):
%s
Return ONLY JSON: {"template": "<exact name>" or null, "candidates": ["<name>", ...]}
Use null with 2-4 candidates when the request fits several templates or none clearly."""

EXTRACT = """You fill in a form from the user's request.
Today is %s. Request language may be Russian or Uzbek.
Fields to fill (key | type | meaning | where in the document):
%s
Return ONLY JSON {"key": value, ...} with values ONLY for fields the request states or clearly implies.
Dates as YYYY-MM-DD (resolve "завтра", "с понедельника", "ertaga" against today). If a duration and a start are given, compute the end date.
Checkbox fields: true only if the request chooses that option.
Write text values in the document language (%s). Do not invent values that are not in the request."""


def _pick(c, text: str, names: list[str]) -> dict:
    if len(names) == 1:
        return {"template": names[0]}
    briefs = {n: _load_schema(c, n) for n in names}
    lines = "\n".join(f"{n}: {b.get('title')} — {b.get('summary')}" for n, b in briefs.items())
    try:
        ans = lt._json(llm.complete(PICK % lines, text, max_tokens=300))
    except Exception as e:
        log.warning("выбор шаблона: %s", e)
        return {"template": None, "candidates": names[:4]}
    t = ans.get("template")
    if t in names:
        return {"template": t}
    return {"template": None, "candidates": [x for x in ans.get("candidates") or [] if x in names][:4] or names[:4]}


def _extract(text: str, fields: list[dict], locale: str) -> dict:
    if not fields:
        return {}
    lines = "\n".join(f"{f['key']} | {f.get('type', 'text')} | {f.get('description', '')} | {(f.get('context') or [''])[0][:120]}"
                      for f in fields)
    try:
        ans = lt._json(llm.complete(EXTRACT % (date.today().isoformat(), lines, locale), text, max_tokens=1200))
    except Exception as e:
        log.warning("извлечение значений: %s", e)
        return {}
    keys = {f["key"] for f in fields}
    return {k: v for k, v in ans.items() if k in keys and v not in (None, "", [])}


ASK_RU = {
    "applicant.full_name": "ФИО заявителя", "applicant.short_name": "Фамилия и инициалы",
    "applicant.position": "Должность", "applicant.department": "Отдел / подразделение",
    "applicant.employee_id": "Табельный номер", "applicant.phone": "Телефон", "applicant.email": "Email",
    "new_full_name": "Новые ФИО", "company.name": "Название компании", "director.full_name": "ФИО директора",
    "manager.full_name": "ФИО руководителя", "date_on": "Дата", "date_from": "С какой даты",
    "date_to": "По какую дату", "period_from": "Рабочий период: с", "period_to": "Рабочий период: по",
    "days": "Сколько дней", "hours": "Сколько часов", "time_from": "Время с", "time_to": "Время до",
    "reason": "Причина", "substitute.full_name": "Кто замещает (должность, ФИО)",
    "passport.series": "Серия паспорта", "passport.number": "Номер паспорта",
    "passport.issued_by": "Кем выдан паспорт", "passport.issued_on": "Когда выдан паспорт", "pinfl": "ПИНФЛ",
    "address": "Адрес", "bank.name": "Банк", "bank.account": "Счёт", "bank.card": "Номер карты",
    "place_from": "Откуда", "place_to": "Куда", "course": "Название курса", "provider": "Учебный центр",
    "count": "Количество", "amount": "Сумма",
}


def _question(f: dict) -> str:
    return ASK_RU.get(f["key"]) or f.get("description") or f["key"]


class FillIn(BaseModel):
    text: str
    applicant_id: str | None = None
    applicant: dict | None = None
    template: str | None = None
    answers: dict = {}


@router.post("/v2/fill")
def fill(body: FillIn, c=Depends(client_of)) -> dict:
    ready = [n for n, st in _statuses(c).items() if st.get("status") == "ready"]
    if not ready:
        return {"status": "choose", "candidates": [], "detail": "Нет разобранных шаблонов"}
    name = body.template if body.template in ready else None
    if name is None:
        p = _pick(c, body.text, ready)
        if p["template"] is None:
            return {"status": "choose", "candidates": [_brief(c, n, {"status": "ready"}) for n in p["candidates"]]}
        name = p["template"]
    s = _load_schema(c, name)

    # данные о людях и компании
    if body.applicant:
        flat = render_tpl.flatten({"applicant": body.applicant})
    else:
        flat = ppl.values(c.people_file, c.profile_file, body.applicant_id)
        if body.applicant_id and not flat.get("applicant.full_name"):
            raise HTTPException(404, f"Сотрудник не найден: {body.applicant_id}")
    prof = json.loads(c.profile_file.read_text(encoding="utf-8")) if c.profile_file.exists() else {}
    for k, v in render_tpl.flatten({x: prof[x] for x in ("company", "director") if isinstance(prof.get(x), dict)}).items():
        if isinstance(v, str):
            flat.setdefault(k, v)

    # из текста запроса — то, чего нет в данных
    values = {k: v for k, v in flat.items() if v}
    values.update({k: v for k, v in render_tpl.flatten(body.answers).items() if v not in (None, "")})
    todo = [f for f in s["fields"] if f["key"] != "today" and f["key"] not in values
            and not (f["key"] == "applicant.short_name" and values.get("applicant.full_name"))]
    locale = (s.get("locale") or "ru").split("+")[0]
    values.update({k: v for k, v in _extract(body.text, todo, locale).items() if k not in values})

    miss = render_tpl.missing(s, values)
    if miss:
        return {"status": "ask", "template": name, "title": s.get("title"),
                "values": {k: v for k, v in values.items() if any(f["key"] == k for f in s["fields"])},
                "asks": [{"key": f["key"], "type": f.get("type"), "question": _question(f),
                          "context": (f.get("context") or [""])[0]} for f in miss]}

    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        out = Path(tmp.name)
    try:
        r = render_tpl.fill(s, values, out)
        data = out.read_bytes()
    finally:
        out.unlink(missing_ok=True)
    return {"status": "ok", "template": name, "title": s.get("title"), "filled": r["filled"],
            "file": base64.b64encode(data).decode(), "filename": f"{_stem(name)}_filled.docx"}
