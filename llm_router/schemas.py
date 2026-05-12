"""HTTP API request/response models."""

from __future__ import annotations

from typing import Literal

from pydantic import BaseModel, Field

ProviderChoice = Literal["auto", "ollama", "groq", "gemini"]


class ChatMessage(BaseModel):
    role: Literal["system", "user", "assistant"]
    content: str


class ChatCompletionRequest(BaseModel):
    messages: list[ChatMessage] = Field(min_length=1)
    model: str | None = Field(default=None, description="Provider-specific model id")
    provider: ProviderChoice = "auto"
    temperature: float = Field(default=0.2, ge=0.0, le=2.0)
    max_tokens: int | None = Field(default=None, ge=1, le=128_000)


class TokenUsage(BaseModel):
    prompt_tokens: int | None = None
    completion_tokens: int | None = None


class RoutingAttempt(BaseModel):
    provider: str
    ok: bool
    latency_ms: float | None = None
    error: str | None = None
    skipped_reason: str | None = None


class RoutingMeta(BaseModel):
    requested_provider: str
    attempts: list[RoutingAttempt]


class ChatCompletionResponse(BaseModel):
    id: str
    provider: str
    model: str
    message: ChatMessage
    usage: TokenUsage
    routing: RoutingMeta


class ProviderHealth(BaseModel):
    name: str
    configured: bool
    default_model: str


class HealthResponse(BaseModel):
    ok: bool
    providers: list[ProviderHealth]
    provider_priority: list[str]


class ProvidersListResponse(BaseModel):
    provider_priority: list[str]
    defaults: dict[str, str]
