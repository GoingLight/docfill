FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 PYTHONUNBUFFERED=1 \
    DOCFILL_DATA=/data DOCFILL_ENV=/app/.env

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY docfill ./docfill

RUN useradd --system --uid 10001 docfill && mkdir -p /data && chown docfill /data
USER docfill
VOLUME ["/data"]
EXPOSE 8010

HEALTHCHECK --interval=30s --timeout=5s --retries=3 \
  CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8010/healthz')" || exit 1

# один воркер: фоновый разбор шаблонов и статусы живут в процессе (см. README)
CMD ["uvicorn", "docfill.api:app", "--host", "0.0.0.0", "--port", "8010", "--workers", "1", "--proxy-headers"]
