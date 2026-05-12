"""FastAPI application."""

from __future__ import annotations

from contextlib import asynccontextmanager

import httpx
from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse

from llm_router.config import Settings, get_settings
from llm_router.observability import RequestIdMiddleware, setup_logging
from llm_router.providers import GeminiProvider, GroqProvider, OllamaProvider
from llm_router.providers.base import ChatProvider
from llm_router.routing.router import route_chat_completion
from llm_router.schemas import (
    ChatCompletionRequest,
    ChatCompletionResponse,
    HealthResponse,
    ProviderHealth,
    ProvidersListResponse,
)


def build_providers(settings: Settings, client: httpx.AsyncClient) -> dict[str, ChatProvider]:
    return {
        "ollama": OllamaProvider(settings, client),
        "groq": GroqProvider(settings, client),
        "gemini": GeminiProvider(settings, client),
    }


@asynccontextmanager
async def lifespan(app: FastAPI):
    settings = get_settings()
    setup_logging(settings.log_level)
    timeout = httpx.Timeout(settings.request_timeout_s)
    client = httpx.AsyncClient(timeout=timeout)
    app.state.http = client
    app.state.settings = settings
    app.state.providers = build_providers(settings, client)
    yield
    await client.aclose()


app = FastAPI(
    title="LLM Router",
    description="Multi-provider chat router with fallbacks (Ollama, Groq, Gemini).",
    version="0.1.0",
    lifespan=lifespan,
)
app.add_middleware(RequestIdMiddleware)


@app.middleware("http")
async def optional_bearer_auth(request: Request, call_next):  # type: ignore[no-untyped-def]
    settings: Settings = request.app.state.settings
    if settings.router_api_key and request.url.path.startswith("/v1"):
        auth = request.headers.get("Authorization", "")
        if auth != f"Bearer {settings.router_api_key}":
            return JSONResponse({"detail": "Unauthorized"}, status_code=401)
    return await call_next(request)


@app.get("/health", response_model=HealthResponse)
async def health(request: Request) -> HealthResponse:
    settings: Settings = request.app.state.settings
    return HealthResponse(
        ok=True,
        providers=[
            ProviderHealth(
                name="ollama",
                configured=settings.ollama_configured(),
                default_model=settings.ollama_default_model,
            ),
            ProviderHealth(
                name="groq",
                configured=settings.groq_configured(),
                default_model=settings.groq_default_model,
            ),
            ProviderHealth(
                name="gemini",
                configured=settings.gemini_configured(),
                default_model=settings.gemini_default_model,
            ),
        ],
        provider_priority=settings.priority_list(),
    )


@app.get("/v1/providers", response_model=ProvidersListResponse)
async def list_providers(request: Request) -> ProvidersListResponse:
    settings: Settings = request.app.state.settings
    return ProvidersListResponse(
        provider_priority=settings.priority_list(),
        defaults={
            "ollama": settings.ollama_default_model,
            "groq": settings.groq_default_model,
            "gemini": settings.gemini_default_model,
        },
    )


@app.post("/v1/chat/completions", response_model=ChatCompletionResponse)
async def chat_completions(
    request: Request,
    body: ChatCompletionRequest,
) -> ChatCompletionResponse:
    settings: Settings = request.app.state.settings
    providers: dict[str, ChatProvider] = request.app.state.providers
    request_id = getattr(request.state, "request_id", "req_unknown")
    return await route_chat_completion(
        settings=settings,
        providers=providers,
        req=body,
        request_id=request_id,
    )
