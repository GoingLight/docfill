"""DocFill — HTTP-сервис.

Админ (заголовок X-Admin-Key):
  POST   /v1/clients {name, locale?}        → {id, name, api_key}   ключ показывается один раз
  GET    /v1/clients
  POST   /v1/clients/{id}/rotate-key        → {api_key}
  DELETE /v1/clients/{id}                   — клиент и все его файлы
Клиент (заголовок X-Api-Key):
  GET/PUT /v1/profile                       — компания и директор для документов
  POST   /v1/people (Excel/CSV) · GET /v1/people?q= · GET /v1/people/count
  /v2/…                                     — шаблоны и заполнение (templates_api.py)
Служебное:
  GET /healthz                              — жив ли сервис (для балансировщика)
  GET /readyz                               — конфигурация и доступность LLM
  GET /                                     — страница управления шаблонами

Запуск: uvicorn docfill.api:app --host 0.0.0.0 --port 8010   (1 воркер, см. README)
"""

from __future__ import annotations

import json
import logging
from pathlib import Path

from fastapi import Depends, FastAPI, File, Header, HTTPException, UploadFile, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from pydantic import BaseModel, Field

from docfill import __version__, config, llm, tenants
from docfill import people as ppl
from docfill.templates_api import client_of, router as templates_router

logging.basicConfig(level=config.LOG_LEVEL, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
log = logging.getLogger("docfill")
logging.getLogger("httpx").setLevel(logging.WARNING)

for problem in config.check():
    log.error("конфигурация: %s", problem)
if not config.ADMIN_KEY or len(config.ADMIN_KEY) < 16:
    raise SystemExit("DOCFILL_ADMIN_KEY не задан или короче 16 символов — сервис не запущен")

app = FastAPI(title="DocFill", version=__version__)
if config.CORS_ORIGINS:
    app.add_middleware(CORSMiddleware, allow_origins=config.CORS_ORIGINS, allow_methods=["*"],
                       allow_headers=["X-Api-Key", "Content-Type"])
app.include_router(templates_router)
WEB = Path(__file__).parent / "web"


# ---------- служебное ----------

@app.get("/healthz", include_in_schema=False)
def healthz() -> dict:
    return {"ok": True, "version": __version__}


@app.get("/readyz", include_in_schema=False)
def readyz() -> dict:
    problems = config.check()
    try:
        llm.complete("Reply with one word.", "ping", max_tokens=3)
        llm_ok = True
    except Exception as e:
        llm_ok = False
        problems.append(f"LLM недоступна: {type(e).__name__}")
    if problems:
        raise HTTPException(status.HTTP_503_SERVICE_UNAVAILABLE, {"ok": False, "problems": problems})
    return {"ok": True, "llm": llm_ok}


@app.get("/", include_in_schema=False)
def index():
    return FileResponse(WEB / "index.html")


# ---------- админ ----------

def _admin(x_admin_key: str | None = Header(default=None)) -> None:
    import hmac
    if not x_admin_key or not hmac.compare_digest(x_admin_key, config.ADMIN_KEY):
        raise HTTPException(status.HTTP_401_UNAUTHORIZED, "Неверный X-Admin-Key")


class ClientIn(BaseModel):
    name: str = Field(min_length=1, max_length=200)
    locale: str = "ru"


@app.post("/v1/clients", dependencies=[Depends(_admin)])
def create_client(body: ClientIn) -> dict:
    c, key = tenants.create(body.name, body.locale)
    log.info("создан клиент %s (%s)", c.id, c.name)
    return {"id": c.id, "name": c.name, "api_key": key}


@app.get("/v1/clients", dependencies=[Depends(_admin)])
def list_clients() -> list[dict]:
    return [{"id": c.id, "name": c.name, "locale": c.locale, "key_prefix": c.key_prefix} for c in tenants.list_all()]


@app.post("/v1/clients/{cid}/rotate-key", dependencies=[Depends(_admin)])
def rotate_key(cid: str) -> dict:
    key = tenants.rotate_key(cid)
    if key is None:
        raise HTTPException(404, "Нет такого клиента")
    log.info("перевыпущен ключ клиента %s", cid)
    return {"id": cid, "api_key": key}


@app.delete("/v1/clients/{cid}", dependencies=[Depends(_admin)])
def delete_client(cid: str) -> dict:
    if not tenants.delete(cid):
        raise HTTPException(404, "Нет такого клиента")
    log.info("удалён клиент %s", cid)
    return {"ok": True}


# ---------- профиль ----------

class ProfileIn(BaseModel):
    company: dict = {}     # {"name": "ООО …"}
    director: dict = {}    # {"full_name": "…", "position": "…"}


@app.put("/v1/profile")
def put_profile(body: ProfileIn, c=Depends(client_of)) -> dict:
    c.profile_file.write_text(json.dumps(body.model_dump(), ensure_ascii=False, indent=1), encoding="utf-8")
    return {"ok": True}


@app.get("/v1/profile")
def get_profile(c=Depends(client_of)) -> dict:
    return json.loads(c.profile_file.read_text(encoding="utf-8")) if c.profile_file.exists() else {}


# ---------- сотрудники ----------

@app.post("/v1/people")
async def upload_people(file: UploadFile = File(...), c=Depends(client_of)) -> dict:
    data = await file.read(config.MAX_UPLOAD_MB * 1024 * 1024 + 1)
    if len(data) > config.MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"Файл больше {config.MAX_UPLOAD_MB} МБ")
    try:
        people = ppl.parse(data, file.filename or "people.csv")
    except Exception as e:
        raise HTTPException(status.HTTP_422_UNPROCESSABLE_ENTITY, str(e)[:300])
    ppl.save(c.people_file, people)
    return {"count": len(people)}


@app.get("/v1/people")
def search_people(q: str = "", c=Depends(client_of)) -> list[dict]:
    people = ppl.load(c.people_file)
    return (ppl.find(people, q) if q else people)[:20]


@app.get("/v1/people/count")
def people_count(c=Depends(client_of)) -> dict:
    return {"count": len(ppl.load(c.people_file))}
