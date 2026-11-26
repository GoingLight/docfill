"""Клиент языковой модели для чата и (по умолчанию) разбора шаблонов.

  LLM_PROVIDER = openai | anthropic   (openai — любой OpenAI-совместимый /chat/completions, напр. vLLM)
  LLM_URL      = https://…/v1
  LLM_TOKEN
  LLM_MODEL
  LLM_TIMEOUT  = 120 (сек)
"""

from __future__ import annotations

import httpx

from docfill.config import env as _env, load_dotenv  # noqa: F401  (load_dotenv — для CLI)


class LLMUnavailable(RuntimeError):
    pass


def complete(system: str, user: str, *, max_tokens: int = 2000, temperature: float = 0.0) -> str:
    provider = (_env("LLM_PROVIDER", "openai") or "openai").lower()
    url = (_env("LLM_URL", "") or "").rstrip("/")
    token = _env("LLM_TOKEN")
    model = _env("LLM_MODEL")
    timeout = float(_env("LLM_TIMEOUT", "120") or 120)
    if not token or not url or not model:
        raise LLMUnavailable("LLM_URL / LLM_TOKEN / LLM_MODEL не заданы")

    if provider == "anthropic":
        body = {"model": model, "max_tokens": max_tokens, "temperature": temperature,
                "system": system, "messages": [{"role": "user", "content": user}]}
        headers = {"x-api-key": token, "anthropic-version": "2023-06-01", "content-type": "application/json"}
        r = httpx.post(f"{url}/messages", headers=headers, json=body, timeout=timeout)
        if r.status_code == 400 and "temperature" in r.text:
            body.pop("temperature")
            r = httpx.post(f"{url}/messages", headers=headers, json=body, timeout=timeout)
        if r.status_code >= 400:
            raise RuntimeError(f"LLM {r.status_code}: {r.text[:300]}")
        return "".join(b.get("text", "") for b in r.json().get("content", []) if b.get("type") == "text")

    r = httpx.post(
        f"{url}/chat/completions",
        headers={"Authorization": f"Bearer {token}", "content-type": "application/json"},
        json={"model": model, "max_tokens": max_tokens, "temperature": temperature,
              "messages": [{"role": "system", "content": system}, {"role": "user", "content": user}]},
        timeout=timeout,
    )
    if r.status_code >= 400:
        raise RuntimeError(f"LLM {r.status_code}: {r.text[:300]}")
    return r.json()["choices"][0]["message"]["content"]
