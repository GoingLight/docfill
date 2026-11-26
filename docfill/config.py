"""Настройки из окружения. .env (путь в DOCFILL_ENV, по умолчанию ./.env)
читается до всего остального; переменные окружения важнее файла."""

from __future__ import annotations

import os
from pathlib import Path


def load_dotenv(path: str | os.PathLike = ".env") -> None:
    """Минимальный .env без зависимостей: KEY=VALUE, # комментарии."""
    try:
        for line in open(path, encoding="utf-8"):
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, _, v = line.partition("=")
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))
    except FileNotFoundError:
        pass


load_dotenv(os.environ.get("DOCFILL_ENV", ".env"))


def env(name: str, default: str | None = None) -> str | None:
    v = os.environ.get(name)
    return v if v not in (None, "") else default


DATA_DIR = Path(env("DOCFILL_DATA", "./data"))
ADMIN_KEY = env("DOCFILL_ADMIN_KEY")
CORS_ORIGINS = [o.strip() for o in (env("DOCFILL_CORS_ORIGINS", "") or "").split(",") if o.strip()]
MAX_UPLOAD_MB = int(env("DOCFILL_MAX_UPLOAD_MB", "20") or 20)
LOG_LEVEL = (env("DOCFILL_LOG_LEVEL", "INFO") or "INFO").upper()


def check() -> list[str]:
    """Проблемы конфигурации, из-за которых сервис не должен стартовать."""
    errs = []
    if not ADMIN_KEY or len(ADMIN_KEY) < 16:
        errs.append("DOCFILL_ADMIN_KEY не задан или короче 16 символов")
    if not env("LLM_TOKEN"):
        errs.append("LLM_TOKEN не задан — без модели шаблоны не разбираются")
    return errs
