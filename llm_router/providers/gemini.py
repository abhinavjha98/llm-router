"""Google AI Studio (Gemini) generateContent API."""

from __future__ import annotations

import httpx

from llm_router.config import Settings
from llm_router.providers.base import ProviderResult
from llm_router.schemas import ChatMessage, TokenUsage


def _messages_to_gemini_contents(messages: list[ChatMessage]) -> tuple[str | None, list[dict]]:
    system_parts: list[str] = []
    contents: list[dict] = []
    for msg in messages:
        if msg.role == "system":
            system_parts.append(msg.content)
            continue
        role = "user" if msg.role == "user" else "model"
        contents.append({"role": role, "parts": [{"text": msg.content}]})
    system_instruction = "\n\n".join(system_parts) if system_parts else None
    return system_instruction, contents


class GeminiProvider:
    name = "gemini"

    def __init__(self, settings: Settings, client: httpx.AsyncClient) -> None:
        self._settings = settings
        self._client = client

    def configured(self) -> bool:
        return self._settings.gemini_configured()

    async def complete(
        self,
        messages: list[ChatMessage],
        *,
        model: str | None,
        temperature: float,
        max_tokens: int | None,
    ) -> ProviderResult:
        m = model or self._settings.gemini_default_model
        key = self._settings.gemini_api_key
        model_id = m.removeprefix("models/")
        url = (
            "https://generativelanguage.googleapis.com/v1beta/"
            f"models/{model_id}:generateContent?key={key}"
        )
        system_instruction, contents = _messages_to_gemini_contents(messages)
        body: dict = {
            "contents": contents,
            "generationConfig": {"temperature": temperature},
        }
        if max_tokens is not None:
            body["generationConfig"]["maxOutputTokens"] = max_tokens
        if system_instruction:
            body["systemInstruction"] = {"parts": [{"text": system_instruction}]}

        r = await self._client.post(url, json=body)
        r.raise_for_status()
        data = r.json()
        candidates = data.get("candidates") or []
        text = ""
        if candidates:
            parts = (candidates[0].get("content") or {}).get("parts") or []
            if parts and "text" in parts[0]:
                text = str(parts[0]["text"])
        usage_raw = data.get("usageMetadata") or {}
        usage = TokenUsage(
            prompt_tokens=usage_raw.get("promptTokenCount"),
            completion_tokens=usage_raw.get("candidatesTokenCount"),
        )
        return ProviderResult(content=text, model=m, usage=usage)
