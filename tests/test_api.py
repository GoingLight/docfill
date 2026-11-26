"""Сквозной тест без настоящей модели: клиент → бланк → разбор → правка →
заполнение с вопросом → готовый docx. Запуск: pytest -q"""

from __future__ import annotations

import base64
import io
import json
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))


@pytest.fixture()
def env(tmp_path, monkeypatch):
    monkeypatch.setenv("DOCFILL_DATA", str(tmp_path / "data"))
    monkeypatch.setenv("DOCFILL_ADMIN_KEY", "test-admin-key-123456")
    monkeypatch.setenv("DOCFILL_ENV", str(tmp_path / "none.env"))
    monkeypatch.setenv("LLM_URL", "http://llm.invalid/v1")
    monkeypatch.setenv("LLM_TOKEN", "x")
    monkeypatch.setenv("LLM_MODEL", "test-model")
    for m in [m for m in sys.modules if m == "docfill" or m.startswith("docfill.")]:
        del sys.modules[m]
    yield tmp_path


def _blank() -> bytes:
    from docx import Document
    d = Document()
    t = d.add_table(rows=1, cols=2)
    t.cell(0, 0).text = "РЕЗОЛЮЦИЯ: ____________ «___» ________ 202___ г."
    t.cell(0, 1).text = "Генеральному директору ООО «Ромашка» Иванову И.И.\nот ______________________\nтел.: +998 ____________"
    d.add_paragraph("ЗАЯВЛЕНИЕ")
    d.add_paragraph("Прошу предоставить отпуск с «___» ________ 202___ г. по «___» ________ 202___ г.")
    d.add_paragraph("[ ] с сохранением зарплаты   [ ] без сохранения")
    d.add_paragraph("«___» ________ 202___ г.   Подпись: ________ / ______________ /")
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


SENT: list[str] = []


def fake_ingest(system, user, max_tokens=0, **kw):
    SENT.append(user)
    if system.startswith("You map"):
        return json.dumps({"applicant.full_name": "applicant.full_name", "applicant.phone": "applicant.phone",
                           "date_from": "date_from", "date_to": "date_to", "today": "today",
                           "applicant.short_name": "applicant.short_name"})
    return json.dumps({
        "service_ids": ["p1"], "title": "ЗАЯВЛЕНИЕ", "summary": "Отпуск", "doc_type": "statement",
        "fields": [{"name": "applicant.full_name"}, {"name": "applicant.phone", "type": "phone"},
                   {"name": "date_from", "type": "date"}, {"name": "date_to", "type": "date"},
                   {"name": "chk_paid", "type": "checkbox"}, {"name": "chk_unpaid", "type": "checkbox"},
                   {"name": "today", "type": "date"}, {"name": "applicant.short_name"}],
        "edits": [
            {"id": "p2", "old": "______________________", "new": "{{ applicant.full_name }}"},
            {"id": "p2", "old": "____________", "new": "{{ applicant.phone }}"},
            {"id": "p4", "old": "«___» ________ 202___ г.", "new": "{{ date_from }}"},
            {"id": "p4", "old": "«___» ________ 202___ г.", "new": "{{ date_to }}"},
            {"id": "p5", "old": "[ ]", "new": "[{% if chk_paid %}X{% endif %}]"},
            {"id": "p5", "old": "[ ]", "new": "[{{ chk_unpaid }}]"},
            {"id": "p6", "old": "«___» ________ 202___ г.", "new": "{{ today }}"},
            {"id": "p6", "old": "______________", "new": "{{ applicant.short_name }}"},
        ]})


def fake_chat(system, user, max_tokens=0, **kw):
    if system.startswith("You pick"):
        return '{"template": null, "candidates": []}'
    return json.dumps({"date_from": "2026-12-01", "date_to": "2026-12-14", "chk_paid": True})


def test_full_flow(env, monkeypatch):
    from fastapi.testclient import TestClient
    from docfill import api, llm
    from docfill.ingest import llm_template as lt

    monkeypatch.setattr(llm, "complete", fake_chat)
    monkeypatch.setattr(lt, "ingest_complete", fake_ingest)
    import docfill.templates_api as ta
    monkeypatch.setattr(ta.llm, "complete", fake_chat)

    c = TestClient(api.app)
    assert c.get("/healthz").json()["ok"]

    # админ
    assert c.post("/v1/clients", json={"name": "T"}).status_code == 401
    r = c.post("/v1/clients", json={"name": "T"}, headers={"X-Admin-Key": "test-admin-key-123456"}).json()
    H = {"X-Api-Key": r["api_key"]}
    db = (Path(os.environ["DOCFILL_DATA"]) / "docfill.db").read_bytes()
    assert r["api_key"].encode() not in db, "ключ не должен храниться в открытом виде"
    assert c.get("/v2/templates", headers={"X-Api-Key": "dk_wrong"}).status_code == 401

    # внешний AI включён → разбор через fake_ingest
    assert c.put("/v2/settings", headers=H, json={"external_ai": True}).json()["external_ai"]

    people = "ФИО,Должность,Email,Телефон\nКаримов Бобур Алишерович,Инженер,b@x.uz,+998901234567\n"
    assert c.post("/v1/people", headers=H, files={"file": ("p.csv", people.encode())}).json()["count"] == 1

    r = c.post("/v2/templates", headers=H, files=[("files", ("otpusk.docx", _blank()))]).json()
    assert r["accepted"] == ["otpusk.docx"]
    bad = c.post("/v2/templates", headers=H, files=[("files", ("x.docx", b"not a docx"))]).json()
    assert bad["rejected"]

    lst = c.get("/v2/templates", headers=H).json()
    assert lst[0]["status"] == "ready", lst

    # маскирование: в модель не ушли ни организация, ни ФИО директора
    assert all("Ромашка" not in u and "Иванову" not in u for u in SENT)

    d = c.get("/v2/templates/otpusk.docx", headers=H).json()
    keys = {f["key"] for f in d["schema"]["fields"]}
    assert {"applicant.full_name", "date_from", "date_to", "chk_paid", "today"} <= keys
    assert c.get("/v2/templates/..%2Fx.docx", headers=H).status_code in (400, 404)

    # подтверждение
    assert c.put("/v2/templates/otpusk.docx/schema", headers=H, json={"fields": [], "confirm": True}).json()["confirmed"]

    r = c.post("/v2/fill", headers=H, json={"text": "отпуск с 1 по 14 декабря", "applicant_id": "b@x.uz",
                                             "template": "otpusk.docx"}).json()
    assert r["status"] == "ok", r
    from docx import Document
    doc = Document(io.BytesIO(base64.b64decode(r["file"])))
    text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        cell.text for t in doc.tables for row in t.rows for cell in row.cells)
    assert "Каримов Бобур Алишерович" in text
    assert "«01» декабря 2026 г." in text and "«14» декабря 2026 г." in text
    assert "[X] с сохранением" in text and "[ ] без сохранения" in text
    assert "Каримов Б.А." in text
    assert "+998 90" in text and "+998 +998" not in text
    assert "РЕЗОЛЮЦИЯ: ____________ «___» ________ 202___ г." in text  # служебное не тронуто

    # перевыпуск ключа: старый перестаёт работать
    cid = c.get("/v1/clients", headers={"X-Admin-Key": "test-admin-key-123456"}).json()[0]["id"]
    new = c.post(f"/v1/clients/{cid}/rotate-key", headers={"X-Admin-Key": "test-admin-key-123456"}).json()["api_key"]
    assert c.get("/v2/templates", headers=H).status_code == 401
    assert c.get("/v2/templates", headers={"X-Api-Key": new}).status_code == 200


def test_requires_admin_key(env, monkeypatch):
    monkeypatch.setenv("DOCFILL_ADMIN_KEY", "short")
    with pytest.raises(SystemExit):
        import docfill.api  # noqa: F401
