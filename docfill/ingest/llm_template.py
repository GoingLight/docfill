"""Разбор шаблона без регулярок: LLM превращает бланк в Jinja-шаблон.

Шаг 1 (разметка). Модель видит весь документ — абзацы и ячейки с id,
переносы строк как ↵ — и возвращает правки {old → new с {{ поле }}},
список полей и пару слов о документе (title, summary).
Шаг 2 (ключи). Второй короткий вызов сопоставляет поля модели с нашими
ключами (KEYS): «дата начала отпуска» → date_from, «рабочий период» →
period_from, ФИО у подписи → applicant.short_name. Не нашлось — поле
остаётся со своим именем и помечается known=false.
Шаг 3. Правки вставляются по runs (форматирование сохраняется), блоки,
которые заполняют после подачи (рег. №, согласования), не трогаются.

Результат рядом с оригиналом:
    <имя>.tpl.docx     — шаблон для docxtpl
    <имя>.schema.json  — поля, контекст каждого, title/summary, заметки
Оригинал не меняется. Человек подтверждает схему на /review (confirmed).

    python -m docfill.ingest.llm_template бланк.docx [--env .env]

Модель для разбора задаётся отдельно от чата (разбор — один раз на
шаблон, нужна сильная модель; чат — много вызовов, хватает дешёвой):
    INGEST_LLM_PROVIDER=anthropic
    INGEST_LLM_TOKEN=...            (ключ Claude API)
    INGEST_LLM_MODEL=claude-sonnet-5-5
    INGEST_LLM_URL=https://api.anthropic.com/v1   (необязательно)
Без INGEST_LLM_TOKEN используется общий LLM_* (как чат).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import time
from pathlib import Path

import httpx

from docx import Document
from docx.oxml.ns import qn

from docfill import llm

SCHEMA_VERSION = 2

# ---------- модель для разбора ----------

def _ienv(name: str, default: str | None = None) -> str | None:
    v = os.environ.get("INGEST_" + name)
    return v if v not in (None, "") else default


def ingest_model() -> str:
    return _ienv("LLM_MODEL", "claude-sonnet-5-5") if _ienv("LLM_TOKEN") else (os.environ.get("LLM_MODEL") or "?")


def ingest_complete(system: str, user: str, *, max_tokens: int = 2000) -> str:
    """Вызов модели разбора: INGEST_LLM_*, иначе общий llm.complete."""
    token = _ienv("LLM_TOKEN")
    if not token:
        return llm.complete(system, user, max_tokens=max_tokens)
    provider = (_ienv("LLM_PROVIDER", "anthropic") or "anthropic").lower()
    model = _ienv("LLM_MODEL", "claude-sonnet-5-5")
    if provider == "anthropic":
        url = (_ienv("LLM_URL", "https://api.anthropic.com/v1") or "").rstrip("/")
        body = {"model": model, "max_tokens": max_tokens, "temperature": 0,
                "system": system, "messages": [{"role": "user", "content": user}]}
        headers = {"x-api-key": token, "anthropic-version": "2023-06-01", "content-type": "application/json"}
        r = httpx.post(f"{url}/messages", headers=headers, json=body, timeout=180)
        if r.status_code == 400 and "temperature" in r.text:
            body.pop("temperature")  # часть моделей не принимает temperature
            r = httpx.post(f"{url}/messages", headers=headers, json=body, timeout=180)
        if r.status_code >= 400:
            raise RuntimeError(f"Claude API {r.status_code}: {r.text[:500]}")
        return "".join(b.get("text", "") for b in r.json().get("content", []) if b.get("type") == "text")
    url = (_ienv("LLM_URL", "https://api.openai.com/v1") or "").rstrip("/")
    r = httpx.post(
        f"{url}/chat/completions",
        headers={"Authorization": f"Bearer {token}", "content-type": "application/json"},
        json={"model": model, "max_tokens": max_tokens, "temperature": 0,
              "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}]},
        timeout=180,
    )
    r.raise_for_status()
    return r.json()["choices"][0]["message"]["content"]


# ---------- наши ключи ----------
# Описание на английском — оно уходит в промпт.

KEYS: dict[str, str] = {
    "applicant.full_name": "applicant's full name (Surname Name Patronymic)",
    "applicant.short_name": "applicant's surname with initials, usually next to the signature line",
    "applicant.position": "applicant's job position",
    "applicant.department": "applicant's department / division / unit",
    "applicant.employee_id": "applicant's personnel (tabel) number",
    "applicant.phone": "applicant's phone number",
    "applicant.email": "applicant's email",
    "new_full_name": "applicant's NEW full name after a name change",
    "company.name": "employer company name",
    "director.full_name": "company director's full name",
    "director.position": "company director's position",
    "manager.full_name": "applicant's direct manager full name",
    "manager.position": "applicant's direct manager position",
    "today": "date the applicant signs / submits the document",
    "date_on": "a single date of the requested event (e.g. the day off), when there is no period",
    "date_from": "start date of the requested leave / absence / remote work / change (the main period of the request)",
    "date_to": "end date of the requested leave / absence / remote work (the main period of the request)",
    "period_from": "start of the WORKING period the leave is granted for (рабочий период / ish davri)",
    "period_to": "end of the WORKING period the leave is granted for",
    "days": "number of days",
    "hours": "number of hours",
    "time_from": "start time (hh:mm)",
    "time_to": "end time (hh:mm)",
    "reason": "reason / grounds for the request",
    "substitute.full_name": "person who substitutes the applicant during absence (name, may include position)",
    "substitute.position": "substitute's position",
    "passport.series": "passport / ID series",
    "passport.number": "passport / ID number",
    "passport.issued_by": "passport issuing authority",
    "passport.issued_on": "passport issue date",
    "pinfl": "PINFL personal identification number",
    "address": "registration / residential address",
    "bank.name": "bank name",
    "bank.account": "bank account / transit account",
    "bank.card": "bank card number",
    "place_from": "departure place / from where",
    "place_to": "destination / to where",
    "course": "training course name",
    "provider": "training provider / organisation",
    "count": "quantity",
    "amount": "money amount",
}

# откуда значение берётся по умолчанию
def source_of(key: str, hint: str | None = None) -> str:
    if key.startswith(("applicant.", "passport.", "bank.")) or key in ("pinfl", "address"):
        return "person"
    if key.startswith(("company.", "director.")):
        return "company"
    if key.startswith(("manager.", "substitute.")):
        return "org"
    if key == "today":
        return "computed"
    return "request" if hint in (None, "", "applicant", "request") else hint


# ---------- обход документа ----------

W_P, W_R, W_T, W_TAB = qn("w:p"), qn("w:r"), qn("w:t"), qn("w:tab")
W_BR, W_CR = qn("w:br"), qn("w:cr")
W_TC, W_TR, W_U, W_RPR = qn("w:tc"), qn("w:tr"), qn("w:u"), qn("w:rPr")


def all_paragraphs(doc):
    """(часть, w:p): шапки → тело (вкл. таблицы) → подвалы. Обход по XML,
    объединённые ячейки не дублируются. Дедуп по самим элементам —
    id() прокси lxml переиспользуется после сборки мусора."""
    seen = set()
    parts = []
    for s in doc.sections:
        for hf in (s.header, s.first_page_header, s.even_page_header):
            if not hf.is_linked_to_previous:
                parts.append(("header", hf._element))
    parts.append(("body", doc.element.body))
    for s in doc.sections:
        for hf in (s.footer, s.first_page_footer, s.even_page_footer):
            if not hf.is_linked_to_previous:
                parts.append(("footer", hf._element))
    for name, el in parts:
        for p in el.iter(W_P):
            if p in seen:
                continue
            seen.add(p)
            yield name, p


def _underlined(r) -> bool:
    rpr = r.find(W_RPR)
    u = rpr.find(W_U) if rpr is not None else None
    return u is not None and u.get(qn("w:val")) not in (None, "none")


def segments(p):
    """[(элемент, run, текст_для_модели)]. Подчёркнутые пробелы/табы → ___,
    переносы строк → ↵."""
    out = []
    for r in p.iter(W_R):
        ul = _underlined(r)
        for ch in r:
            if ch.tag == W_T:
                txt = ch.text or ""
                if ul and txt and not txt.strip():
                    txt = "_" * len(txt)
                out.append((ch, r, txt))
            elif ch.tag == W_TAB:
                out.append((ch, r, "____" if ul else "\t"))
            elif ch.tag in (W_BR, W_CR):
                out.append((ch, r, " ↵ "))
    return out


def para_text(p) -> str:
    return "".join(t for _, _, t in segments(p))


def _cell_pos(p):
    tc = p.getparent()
    while tc is not None and tc.tag != W_TC:
        tc = tc.getparent()
    if tc is None:
        return None
    tr = tc.getparent()
    tbl = tr.getparent()
    rows = [x for x in tbl if x.tag == W_TR]
    cells = [x for x in tr if x.tag == W_TC]
    return tbl, rows.index(tr), cells.index(tc)


def outline(doc):
    """Текст для модели и {id: w:p}."""
    lines, index, tables = [], {}, {}
    n = 0
    for part, p in all_paragraphs(doc):
        txt = para_text(p)
        pos = _cell_pos(p)
        if not txt.strip() and pos is None:
            continue
        n += 1
        pid = f"p{n}"
        index[pid] = p
        tag = pid + (f" | {part}" if part != "body" else "")
        if pos is not None:
            tbl, r, c = pos
            tables.setdefault(tbl, len(tables) + 1)
            tag += f" | table{tables[tbl]} r{r + 1} c{c + 1}"
        lines.append(f"[{tag}] {txt if txt.strip() else '<EMPTY CELL>'}")
    return "\n".join(lines), index


# ---------- вставка правки ----------

PH_RE = re.compile(r"\{\{.*?\}\}|\d+")
NAME_RE = re.compile(r"\{\{\s*([a-zA-Z_][\w.]*)\s*\}\}")


def _fuzzy(old: str):
    """Модель ошибается в числе _, пробелах, кавычках, многоточиях."""
    out, i = [], 0
    while i < len(old):
        ch = old[i]
        if ch == "_":
            while i < len(old) and old[i] == "_":
                i += 1
            out.append(r"_+")
            continue
        if ch.isspace():
            while i < len(old) and old[i].isspace():
                i += 1
            out.append(r"\s*")
            continue
        if ch in "«»\"“”„":
            out.append(r"[«»\"“”„]")
        elif ch == "…" or old.startswith("...", i):
            out.append(r"(?:…|\.{2,})")
            i += 3 if ch == "." else 1
            continue
        elif ch == ".":
            out.append(r"\.+")
        else:
            out.append(re.escape(ch))
        i += 1
    return re.compile("".join(out))


def _span(full: str, old: str):
    if not old.startswith(""):
        full = PH_RE.sub(lambda m: "\x00" * len(m.group()), full)
    i = full.find(old)
    if i >= 0:
        a, b = i, i + len(old)
    else:
        m = _fuzzy(old.strip()).search(full) if old.strip() else None
        if not m or m.end() <= m.start():
            return None
        a, b = m.start(), m.end()
    if full[a] == "_":  # модель скопировала кусок линии — берём всю
        while a > 0 and full[a - 1] == "_":
            a -= 1
    if full[b - 1] == "_":
        while b < len(full) and full[b] == "_":
            b += 1
    return a, b


def apply_edit(p, old: str, new: str):
    """Заменить old на new внутри абзаца, сохраняя runs. Возвращает
    исходный совпавший текст или None."""
    if old.strip().upper() in ("<EMPTY CELL>", "EMPTY CELL"):
        old = ""
    segs = segments(p)
    full = "".join(t for _, _, t in segs)
    if old == "":
        if full.strip():
            return None
        r = p.makeelement(W_R, {})
        t = r.makeelement(W_T, {})
        t.text = new
        t.set(qn("xml:space"), "preserve")
        r.append(t)
        p.append(r)
        return ""
    span = _span(full, old)
    if span is None:
        return None
    start, end = span
    matched = full[start:end]
    pos, placed = 0, False
    for el, _run, txt in segs:
        s, e = pos, pos + len(txt)
        pos = e
        if e <= start or s >= end:
            continue
        keep_l = txt[: start - s] if s < start else ""
        keep_r = txt[end - s:] if e > end else ""
        if el.tag in (W_BR, W_CR):
            continue
        if el.tag == W_TAB:
            if not placed:
                t = el.makeelement(W_T, {})
                t.text = new
                t.set(qn("xml:space"), "preserve")
                el.addprevious(t)
                placed = True
            el.getparent().remove(el)
            continue
        if not placed:
            el.text, placed = keep_l + new + keep_r, True
        else:
            el.text = keep_r
        el.set(qn("xml:space"), "preserve")
    return matched if placed else None


DATE_KEYS = {"today", "date_on", "date_from", "date_to", "period_from", "period_to", "passport.issued_on"}


def _type(name: str, hint: str | None) -> str:
    if name in DATE_KEYS:
        return "date"
    if name.split(".")[-1].startswith("chk_"):
        return "checkbox"
    if name in ("days", "hours", "count"):
        return "number"
    if name in ("time_from", "time_to"):
        return "time"
    return hint if hint in ("text", "date", "number", "choice", "checkbox", "phone", "email", "time") else "text"


_TAG_IF = re.compile(r"\{%-?\s*if\s+([A-Za-z_][\w.]*)\s*-?%\}.*?\{%-?\s*endif\s*-?%\}", re.S)
_TAG_NAME = re.compile(r"\{%-?\s*([A-Za-z_][\w.]*)\s*-?%\}")
_TAG_ANY = re.compile(r"\{%.*?%\}|\{#.*?#\}", re.S)


def jinja_safe(s: str) -> str:
    """В шаблоне допустимы только {{ имя }}. Модель иногда пишет {% имя %}
    или условия {% if %}…{% endif %} — docxtpl на них падает."""
    s = _TAG_IF.sub(lambda m: "{{ %s }}" % m.group(1), s)
    s = _TAG_NAME.sub(lambda m: "{{ %s }}" % m.group(1)
                      if m.group(1) not in ("if", "else", "elif", "endif", "for", "endfor") else m.group(0), s)
    s = _TAG_ANY.sub("", s)
    return s.replace("{%", "{ %").replace("%}", "% }").replace("{#", "{ #")


def _contexts(doc) -> dict[str, list[str]]:
    """{поле: [окрестность каждого вхождения]} в порядке документа."""
    out: dict[str, list[str]] = {}
    for _part, p in all_paragraphs(doc):
        txt = para_text(p).replace(" ↵ ", " / ")
        for m in NAME_RE.finditer(txt):
            n = m.group(1)
            left = NAME_RE.sub("…", txt[:m.start()])[-90:]
            right = NAME_RE.sub("…", txt[m.end():])[:40]
            out.setdefault(n, [])
            if len(out[n]) < 3:
                out[n].append((left + "⟦" + n + "⟧" + right).strip())
    return out


def _rename(doc, mapping: dict[str, str]) -> None:
    """Переименовать плейсхолдеры одновременно (date_from→period_from и
    vacation_start→date_from не мешают друг другу). Плейсхолдер всегда
    лежит в одном w:t — так его вставил apply_edit."""
    def sub(m):
        n = m.group(1)
        return "{{ %s }}" % mapping.get(n, n)
    for _part, p in all_paragraphs(doc):
        for t in p.iter(W_T):
            if t.text and "{{" in t.text:
                t.text = NAME_RE.sub(sub, t.text)


# ---------- LLM ----------

MARKUP = """You convert a fill-in office form (Word document) into a Jinja template.
You receive the document as numbered lines: [id | optional location] text.
Lines inside tables show table/row/column so you can see which cell is a label and which is the value cell.
Underscores ___ are blank lines to fill. <EMPTY CELL> is an empty table cell. ↵ is a line break inside the same paragraph (never include it in "old").

Find every place the APPLICANT (the employee writing the form) or the system must fill in, and replace it with a Jinja placeholder.
Blanks can look like: ____, «___» ______ 20__ г., 20__ yil «__» ______, [specify ...], [choose A / B], [ ], an empty value cell next to a label, an example value in brackets.

Return ONLY JSON, no prose:
{"service_ids":["ids of lines filled by OTHER people, not the applicant: resolutions, approvals (СОГЛАСОВАНО / KELISHILDI), HR or registration marks, incoming number"],
 "title":"short document title as written","summary":"one sentence: what the applicant asks for","doc_type":"statement|notice|explanatory|memo|other",
 "fields":[{"name":"...","description":"what exactly goes here, in English","type":"text|date|number|choice|checkbox|phone|email|time","source":"applicant|company|manager|other_person|request|computed","after_submission":false,"options":[]}],
 "edits":[{"id":"p12","old":"exact substring copied from that line","new":"replacement text with {{ name }}"}]}

Decide "service_ids" FIRST, before writing edits. Never put edits into service lines.
The "id" MUST be one of the ids shown in square brackets (like p12). Never invent ids. List edits in document order.
"after_submission": true for anything written AFTER the applicant submits the form: incoming/registration number and date, approval or rejection marks, manager/security/HR/director decisions, their signatures and dates. Do not create edits for those at all.

Rules:
- "old" MUST be copied from the line text (including underscores and spaces). Keep it as short as possible: only the blank. Do not include label text that should stay.
- For an <EMPTY CELL> use "old": "" and "new": "{{ name }}".
- A whole date blank like «___» ________ 20__ г. becomes one placeholder (the value will be a formatted date).
- Checkbox "[ ]" becomes "[{{ chk_<option> }}]" with one checkbox field per option.
- Choice "[A / B]" becomes "{{ name }}" with type choice and "options".
- Use these names when they fit: %s. Otherwise invent snake_case names. The same value used twice reuses the same name.
- If the document repeats the same text in Uzbek and Russian, give the Uzbek copy the suffix _uz when the value text differs by language (dates, positions), otherwise reuse the name.
- Leave signature lines (where the person signs by hand) as they are.
- Next to the APPLICANT's signature: the date is {{ today }}, and the name blank after the signature line (like "/ ______ /") is {{ applicant.short_name }}.
- Never rewrite or delete normal text. Only replace blanks.
"""

MAP = """You map form fields to a fixed dictionary of keys.
For every field decide which dictionary key holds exactly the same value. Use the field description and the line it appears in.
If nothing in the dictionary means the same value, answer null — do not force a match.
Two different fields must not get the same key unless they truly hold the same value.
Return ONLY JSON: {"field_name": "key or null", ...}

Dictionary:
%s
"""


def _json(raw: str):
    m = re.search(r"```(?:json)?\s*(.*?)```", raw, re.S)
    if m:
        raw = m.group(1)
    a, b = raw.find("{"), raw.rfind("}")
    if a < 0 or b < 0:
        raise ValueError("в ответе нет JSON")
    return json.loads(raw[a:b + 1])


# ---------- маскирование ----------
# Модели не нужны имена и реквизиты: она ищет пустые места, а не значения.
# Перед отправкой ФИО, организации, номера, email, телефоны → метки
# [ПЕРСОНА_1], [ОРГ_1]…; ответ модели расшифровывается обратно.

_UP, _LO = "А-ЯЁЎҚҒҲA-Z", "а-яёўқғҳa-z"
MASKS = [
    ("ОРГ", re.compile(r"\b(?:ООО|ОАО|ЗАО|АО|ЧП|ИП|ГУП|МЧЖ|MChJ|MCHJ|AJ|QK|XK|LLC|JSC|Ltd)\.?\s*[«\"“][^»\"”\n]{2,80}[»\"”]")),
    ("EMAIL", re.compile(r"[\w.+-]+@[\w-]+\.[\w.]+")),
    ("ТЕЛ", re.compile(r"\+\s?\d[\d\s()-]{8,}\d")),
    ("ЧИСЛО", re.compile(r"(?<![\d_])\d[\d\s]{5,}\d(?![\d_])")),
    # Фамилия И.О. / И.О. Фамилия (любой падеж)
    ("ПЕРСОНА", re.compile(rf"\b[{_UP}][{_LO}‘'ʻ]+\s+[{_UP}]\.\s?[{_UP}]\.(?!\s?[{_UP}]\.)|\b[{_UP}]\.\s?[{_UP}]\.\s?[{_UP}][{_LO}‘'ʻ]+")),
    # Фамилия Имя Отчество
    ("ПЕРСОНА", re.compile(rf"\b[{_UP}][{_LO}]+\s+[{_UP}][{_LO}]+\s+[{_UP}][{_LO}]+(?:вич|вна|вичу|вне|вича|вны|ovich|ovna|o‘g‘li|qizi)\b")),
]


class Masker:
    def __init__(self):
        self.back: dict[str, str] = {}   # метка → оригинал
        self.fwd: dict[str, str] = {}    # оригинал → метка

    def mask(self, text: str) -> str:
        for kind, rx in MASKS:
            def sub(m, kind=kind):
                orig = m.group(0)
                if "[" in orig:
                    return orig
                if orig not in self.fwd:
                    n = sum(1 for k in self.back if k.startswith(f"[{kind}_")) + 1
                    tag = f"[{kind}_{n}]"
                    self.fwd[orig], self.back[tag] = tag, orig
                return self.fwd[orig]
            text = rx.sub(sub, text)
        return text

    def unmask(self, text):
        if not isinstance(text, str) or "[" not in text:
            return text
        return re.sub(r"\[(?:ОРГ|EMAIL|ТЕЛ|ЧИСЛО|ПЕРСОНА)_\d+\]", lambda m: self.back.get(m.group(0), m.group(0)), text)


def _ask(complete, system: str, user: str, max_tokens: int):
    raw = complete(system, user, max_tokens=max_tokens)
    try:
        return _json(raw)
    except Exception:
        return _json(complete(system, user + "\n\nReturn ONLY the JSON object.", max_tokens=max_tokens))


def _clean_name(n: str) -> str:
    n = re.sub(r"[^\w.]", "_", str(n).strip()).strip("._")
    return n if n and not n[0].isdigit() else f"f_{n}"


def _locale(text: str) -> str:
    uz = len(re.findall(r"[ўқғҳЎҚҒҲ]|\b(?:yil|kuni|bo[‘'`]limi|lavozimi|ariza)\b", text))
    ru = len(re.findall(r"[ыэъЫЭЪ]|\b(?:прошу|заявление|года?)\b", text, re.I))
    if uz and ru and min(uz, ru) * 4 >= max(uz, ru):
        return "ru+uz"
    return "uz" if uz > ru else "ru"


# ---------- главное ----------

def build(path: Path, complete=ingest_complete, out_dir: Path | None = None, mask: bool = True) -> dict:
    """Разобрать бланк: сохранить <имя>.tpl.docx и <имя>.schema.json."""
    path = Path(path)
    out_dir = Path(out_dir or path.parent)
    t0 = time.time()
    doc = Document(str(path))
    text, index = outline(doc)
    ids = list(index)
    notes: list[str] = []

    mk = Masker()
    sent = mk.mask(text) if mask else text
    if mask and mk.back:
        notes.append(f"скрыто от модели: {len(mk.back)} (ФИО, организации, номера)")
    ans = _ask(complete, MARKUP % ", ".join(KEYS), "Document:\n" + sent, 6000)
    for k in ("title", "summary"):
        ans[k] = mk.unmask(ans.get(k))
    raw_fields = {}
    for f in ans.get("fields") or []:
        if isinstance(f, dict) and f.get("name"):
            raw_fields[_clean_name(f["name"])] = f
    edits = [e for e in ans.get("edits") or [] if isinstance(e, dict)]

    # имена из правок, которых нет в fields
    for e in edits:
        for n in NAME_RE.findall(str(e.get("new", ""))):
            raw_fields.setdefault(_clean_name(n), {"name": n, "type": "text"})

    late = {n for n, f in raw_fields.items() if f.get("after_submission")}
    service = {str(i) for i in ans.get("service_ids") or [] if str(i) in index}
    if service:
        notes.append("служебные строки (не заполняются): " + ", ".join(sorted(service, key=ids.index)))

    # шаг 2: вставка правок по порядку документа (имена пока модельные)
    ok, bad, skipped = [], [], []
    masks: list[tuple[str, str, str]] = []
    cur = 0
    for e in edits:
        pid, old, new = str(e.get("id", "")), mk.unmask(str(e.get("old", ""))), mk.unmask(str(e.get("new", "")))
        new = jinja_safe(new)
        names = [_clean_name(n) for n in NAME_RE.findall(new)]
        if not names:
            skipped.append(e)
            continue
        is_late = any(n in late for n in names)
        if pid in service and not is_late and not any(n in KEYS for n in names):
            skipped.append(e)  # поле резолюции/согласования, не заявителя
            late.update(names)
            continue
        if is_late:
            if not old:
                skipped.append(e)
                continue
            new = f"\ue000{len(masks)}\ue000"  # занимаем место, чтобы даты заявителя не легли сюда
        else:
            new = NAME_RE.sub(lambda m: "{{ %s }}" % _clean_name(m.group(1)), new)
        order = ([ids.index(pid)] if pid in index else []) + list(range(cur, len(ids))) + list(range(cur))
        done = got_text = None
        for k in dict.fromkeys(order):
            if not is_late and ids[k] in service:
                continue  # заявитель не пишет в резолюции и согласования
            got_text = apply_edit(index[ids[k]], old, new)
            if got_text is not None:
                done = k
                break
        if done is None:
            (skipped if is_late else bad).append(e)
            continue
        cur = done
        if is_late:
            masks.append((ids[done], new, got_text))
        else:
            ok.append({"id": ids[done], "new": new})
    for pid, mark, orig in masks:
        apply_edit(index[pid], mark, orig)
    if bad:
        notes.append(f"не вставлено правок: {len(bad)} — " + "; ".join(repr(str(e.get('old', ''))[:30]) for e in bad))

    # контекст каждого поля — окрестность плейсхолдера в шаблоне
    ctx = _contexts(doc)

    # шаг 3: сопоставление с KEYS (чекбоксы/выборы — свои имена)
    to_map = {n: raw_fields.get(n, {}) for n in ctx
              if n not in late and _type(n, raw_fields.get(n, {}).get("type")) not in ("checkbox", "choice")}
    mapping: dict[str, str] = {}
    if to_map:
        user = "\n".join(
            f"- {n}: {to_map[n].get('description', '')} | type {to_map[n].get('type', 'text')} | in text: {ctx[n][0]}"
            for n in to_map)
        try:
            got = _ask(complete, MAP % "\n".join(f"{k}: {v}" for k, v in KEYS.items()),
                       mk.mask(user) if mask else user, 1500)
        except Exception as ex:  # без сопоставления — имена модели
            got = {}
            notes.append(f"сопоставление ключей не удалось: {ex}")
        taken: dict[str, str] = {}
        for n in to_map:
            k = got.get(n) if isinstance(got, dict) else None
            if k not in KEYS and n in KEYS:
                k = n
            if k in KEYS:
                if k in taken:
                    notes.append(f"{n} и {taken[k]} оба → {k}; {n} оставлен как есть")
                    continue
                taken[k] = n
                if k != n:
                    mapping[n] = k
    if mapping:
        _rename(doc, mapping)
        ctx = _contexts(doc)

    tpl = out_dir / f"{path.stem}.tpl.docx"
    doc.save(str(tpl))
    fields = []
    for n in ctx:  # только реально вставленные, в порядке документа
        model = next((m for m, k in mapping.items() if k == n), n)
        orig = raw_fields.get(model, {})
        fields.append({
            "key": n,
            "known": n in KEYS,
            "model_name": model,
            "description": KEYS.get(n) or orig.get("description", ""),
            "type": _type(n, orig.get("type")),
            "source": source_of(n, orig.get("source")),
            "options": orig.get("options") or [],
            "required": n not in ("new_full_name",),
            "context": ctx[n],
        })

    schema = {
        "version": SCHEMA_VERSION,
        "source_file": path.name,
        "template_file": tpl.name,
        "title": ans.get("title"),
        "summary": ans.get("summary"),
        "doc_type": ans.get("doc_type"),
        "locale": _locale(text),
        "fields": fields,
        "skipped_after_submission": sorted(late),
        "notes": notes,
        "confirmed": False,
        "stats": {"edits_ok": len(ok), "edits_failed": len(bad), "skipped": len(skipped),
                  "seconds": round(time.time() - t0, 1),
                  "model": ingest_model() if complete is ingest_complete else os.environ.get("LLM_MODEL"),
                  "masked": len(mk.back)},
    }
    (out_dir / f"{path.stem}.schema.json").write_text(json.dumps(schema, ensure_ascii=False, indent=2), encoding="utf-8")
    return schema


def main():
    ap = argparse.ArgumentParser(description="Разбор бланков через LLM → tpl.docx + schema.json")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--env", default=".env")
    ap.add_argument("--out", help="папка результата (по умолчанию рядом с файлом)")
    ap.add_argument("--local", action="store_true", help="разбирать общей моделью LLM_* (Gemma), не INGEST_*")
    ap.add_argument("--show-masked", action="store_true", help="показать, что уходит в модель, и выйти")
    a = ap.parse_args()
    llm.load_dotenv(a.env)
    if a.show_masked:
        for f in a.files:
            print(Masker().mask(outline(Document(f))[0]), "\n")
        return
    fn = llm.complete if a.local else ingest_complete
    print(f"модель разбора: {os.environ.get('LLM_MODEL') if a.local else ingest_model()}\n")
    for f in a.files:
        p = Path(f)
        if p.name.endswith(".tpl.docx"):
            continue
        try:
            out = Path(a.out) if a.out else None
            if out:
                out.mkdir(parents=True, exist_ok=True)
            s = build(p, complete=fn, out_dir=out)
        except Exception as ex:
            print(f"{p.name}: ОШИБКА {type(ex).__name__}: {ex}\n")
            continue
        st = s["stats"]
        print(f"{p.name}: «{s['title']}» [{s['locale']}] — {len(s['fields'])} полей, "
              f"правок {st['edits_ok']} / не встало {st['edits_failed']}, {st['seconds']} c")
        for f in s["fields"]:
            mark = " " if f["known"] else "*"
            print(f"  {mark} {f['key']:<24} {f['type']:<9} {f['source']:<8} {f['context'][0][:70]}")
        for n in s["notes"]:
            print(f"  ! {n}")
        print()


if __name__ == "__main__":
    main()
