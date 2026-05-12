"""Ollama local chat API."""

from __future__ import annotations

import httpx

from llm_router.config import Settings
from llm_router.providers.base import ProviderResult
from llm_router.schemas import ChatMessage


class OllamaProvider:
    name = "ollama"

    def __init__(self, settings: Settings, client: httpx.AsyncClient) -> None:
        self._settings = settings
        self._client = client

    def configured(self) -> bool:
        return self._settings.ollama_configured()

    async def complete(
        self,
        messages: list[ChatMessage],
        *,
        model: str | None,
        temperature: float,
        max_tokens: int | None,
    ) -> ProviderResult:
        m = model or self._settings.ollama_default_model
        base = self._settings.ollama_base_url.rstrip("/")
        url = f"{base}/api/chat"
        body: dict = {
            "model": m,
            "messages": [msg.model_dump() for msg in messages],
            "stream": False,
            "options": {"temperature": temperature},
        }
        if max_tokens is not None:
            body["options"]["num_predict"] = max_tokens

        r = await self._client.post(url, json=body)
        r.raise_for_status()
        data = r.json()
        msg = data.get("message") or {}
        content = msg.get("content") or ""
        return ProviderResult(content=str(content), model=m, usage=None)
