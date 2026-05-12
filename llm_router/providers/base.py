"""Provider protocol and shared types."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Protocol, runtime_checkable

from llm_router.schemas import ChatMessage, TokenUsage


@dataclass
class ProviderResult:
    content: str
    model: str
    usage: TokenUsage | None = None


@runtime_checkable
class ChatProvider(Protocol):
    name: str

    def configured(self) -> bool: ...

    async def complete(
        self,
        messages: list[ChatMessage],
        *,
        model: str | None,
        temperature: float,
        max_tokens: int | None,
    ) -> ProviderResult: ...
