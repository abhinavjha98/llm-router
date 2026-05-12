"""Groq OpenAI-compatible chat API."""

from __future__ import annotations

import httpx

from llm_router.config import Settings
from llm_router.providers.base import ProviderResult
from llm_router.schemas import ChatMessage, TokenUsage

GROQ_CHAT_URL = "https://api.groq.com/openai/v1/chat/completions"


class GroqProvider:
    name = "groq"

    def __init__(self, settings: Settings, client: httpx.AsyncClient) -> None:
        self._settings = settings
        self._client = client

    def configured(self) -> bool:
        return self._settings.groq_configured()

    async def complete(
        self,
        messages: list[ChatMessage],
        *,
        model: str | None,
        temperature: float,
        max_tokens: int | None,
    ) -> ProviderResult:
        m = model or self._settings.groq_default_model
        body: dict = {
            "model": m,
            "messages": [msg.model_dump() for msg in messages],
            "temperature": temperature,
        }
        if max_tokens is not None:
            body["max_tokens"] = max_tokens

        r = await self._client.post(
            GROQ_CHAT_URL,
            headers={"Authorization": f"Bearer {self._settings.groq_api_key}"},
            json=body,
        )
        r.raise_for_status()
        data = r.json()
        choice = (data.get("choices") or [{}])[0]
        msg = choice.get("message") or {}
        content = msg.get("content") or ""
        usage_raw = data.get("usage") or {}
        usage = TokenUsage(
            prompt_tokens=usage_raw.get("prompt_tokens"),
            completion_tokens=usage_raw.get("completion_tokens"),
        )
        return ProviderResult(content=str(content), model=m, usage=usage)
