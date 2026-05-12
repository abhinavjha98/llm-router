"""HTTP API tests with mocked outbound provider calls."""

from __future__ import annotations

import httpx
import pytest
import respx
from fastapi.testclient import TestClient

from llm_router.config import get_settings
from llm_router.main import app


def test_health_ok(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("ROUTER_API_KEY", raising=False)
    monkeypatch.setenv("GROQ_API_KEY", "")
    monkeypatch.setenv("GEMINI_API_KEY", "")
    get_settings.cache_clear()
    with TestClient(app) as client:
        r = client.get("/health")
    assert r.status_code == 200
    data = r.json()
    assert data["ok"] is True
    assert {p["name"] for p in data["providers"]} == {"ollama", "groq", "gemini"}


@respx.mock
def test_chat_groq_only(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("ROUTER_API_KEY", raising=False)
    monkeypatch.setenv("GROQ_API_KEY", "test-key")
    monkeypatch.setenv("PROVIDER_PRIORITY", "groq")
    monkeypatch.setenv("GEMINI_API_KEY", "")
    get_settings.cache_clear()

    respx.post("https://api.groq.com/openai/v1/chat/completions").mock(
        return_value=httpx.Response(
            200,
            json={
                "choices": [{"message": {"role": "assistant", "content": "Hello from Groq"}}],
                "usage": {"prompt_tokens": 5, "completion_tokens": 3},
            },
        )
    )

    with TestClient(app) as client:
        r = client.post(
            "/v1/chat/completions",
            json={
                "messages": [{"role": "user", "content": "Hi"}],
                "provider": "groq",
            },
        )
    assert r.status_code == 200
    body = r.json()
    assert body["provider"] == "groq"
    assert body["message"]["content"] == "Hello from Groq"
    assert body["routing"]["requested_provider"] == "groq"
    assert len(body["routing"]["attempts"]) == 1
    assert body["routing"]["attempts"][0]["ok"] is True


@respx.mock
def test_auto_fallback_ollama_to_groq(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.delenv("ROUTER_API_KEY", raising=False)
    monkeypatch.setenv("GROQ_API_KEY", "test-key")
    monkeypatch.setenv("GEMINI_API_KEY", "")
    monkeypatch.setenv("PROVIDER_PRIORITY", "ollama,groq")
    get_settings.cache_clear()

    respx.post("http://127.0.0.1:11434/api/chat").mock(
        return_value=httpx.Response(500, text="down"),
    )
    respx.post("https://api.groq.com/openai/v1/chat/completions").mock(
        return_value=httpx.Response(
            200,
            json={"choices": [{"message": {"role": "assistant", "content": "fallback ok"}}]},
        )
    )

    with TestClient(app) as client:
        r = client.post(
            "/v1/chat/completions",
            json={"messages": [{"role": "user", "content": "Hi"}], "provider": "auto"},
        )
    assert r.status_code == 200
    body = r.json()
    assert body["provider"] == "groq"
    assert body["message"]["content"] == "fallback ok"
    attempts = body["routing"]["attempts"]
    assert len(attempts) == 2
    assert attempts[0]["provider"] == "ollama"
    assert attempts[0]["ok"] is False
    assert attempts[1]["provider"] == "groq"
    assert attempts[1]["ok"] is True


def test_bearer_required(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("ROUTER_API_KEY", "secret")
    get_settings.cache_clear()
    with TestClient(app) as client:
        r = client.post(
            "/v1/chat/completions",
            json={"messages": [{"role": "user", "content": "Hi"}], "provider": "groq"},
        )
    assert r.status_code == 401

    with TestClient(app) as client:
        r2 = client.get("/health")
    assert r2.status_code == 200
