"""Try providers in order with timeouts and structured routing metadata."""

from __future__ import annotations

import asyncio
import logging
import time
from collections.abc import Mapping

import httpx
from fastapi import HTTPException

from llm_router.config import Settings
from llm_router.providers.base import ChatProvider
from llm_router.schemas import (
    ChatCompletionRequest,
    ChatCompletionResponse,
    ChatMessage,
    RoutingAttempt,
    RoutingMeta,
    TokenUsage,
)

logger = logging.getLogger(__name__)


def _provider_chain(settings: Settings, req: ChatCompletionRequest) -> list[str]:
    if req.provider == "auto":
        return list(settings.priority_list())
    return [req.provider]


def _error_message(exc: BaseException) -> str:
    if isinstance(exc, httpx.HTTPStatusError):
        try:
            body = exc.response.text[:300]
            return f"http_{exc.response.status_code}: {body}"
        except Exception:
            return f"http_{exc.response.status_code}"
    if isinstance(exc, httpx.TimeoutException):
        return "httpx_timeout"
    return f"{type(exc).__name__}: {exc}"


async def route_chat_completion(
    *,
    settings: Settings,
    providers: Mapping[str, ChatProvider],
    req: ChatCompletionRequest,
    request_id: str,
) -> ChatCompletionResponse:
    """Run completion with optional multi-provider fallback (``provider=auto``)."""

    attempts: list[RoutingAttempt] = []
    chain = _provider_chain(settings, req)
    effective_model = req.model if req.provider != "auto" else None

    for name in chain:
        provider = providers.get(name)
        if provider is None:
            attempts.append(
                RoutingAttempt(
                    provider=name,
                    ok=False,
                    skipped_reason="unknown_provider",
                )
            )
            continue
        if not provider.configured():
            attempts.append(
                RoutingAttempt(
                    provider=name,
                    ok=False,
                    skipped_reason="not_configured",
                )
            )
            continue

        t0 = time.perf_counter()
        try:
            result = await asyncio.wait_for(
                provider.complete(
                    req.messages,
                    model=effective_model,
                    temperature=req.temperature,
                    max_tokens=req.max_tokens,
                ),
                timeout=settings.request_timeout_s,
            )
        except TimeoutError:
            latency_ms = (time.perf_counter() - t0) * 1000
            attempts.append(
                RoutingAttempt(
                    provider=name,
                    ok=False,
                    latency_ms=round(latency_ms, 2),
                    error="asyncio_timeout",
                )
            )
            continue
        except Exception as exc:
            latency_ms = (time.perf_counter() - t0) * 1000
            attempts.append(
                RoutingAttempt(
                    provider=name,
                    ok=False,
                    latency_ms=round(latency_ms, 2),
                    error=_error_message(exc),
                )
            )
            logger.warning(
                "provider_failed request_id=%s provider=%s error=%s",
                request_id,
                name,
                exc,
            )
            continue

        latency_ms = (time.perf_counter() - t0) * 1000
        attempts.append(
            RoutingAttempt(
                provider=name,
                ok=True,
                latency_ms=round(latency_ms, 2),
            )
        )
        usage = result.usage if result.usage is not None else TokenUsage()
        return ChatCompletionResponse(
            id=request_id,
            provider=name,
            model=result.model,
            message=ChatMessage(role="assistant", content=result.content),
            usage=usage,
            routing=RoutingMeta(requested_provider=req.provider, attempts=attempts),
        )

    raise HTTPException(
        status_code=503,
        detail={
            "error": "all_providers_failed",
            "request_id": request_id,
            "attempts": [a.model_dump() for a in attempts],
        },
    )
