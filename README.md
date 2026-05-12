# LLM Router

**Multi-provider chat API in FastAPI** — route requests across **Ollama** (local), **Groq**, and **Google Gemini** (AI Studio) with **automatic fallback**, **timeouts**, and **structured routing metadata** on every response. Useful as a small “orchestration-lite” pattern for portfolios and internal tools.

---

## Repository metadata (for GitHub)

| Field | Suggested value |
|--------|------------------|
| **Repository name** | `llm-router` |
| **Description** | FastAPI multi-model LLM router: Ollama, Groq, Gemini with auto-fallback, timeouts, and routing metadata. |
| **Topics** | `fastapi`, `python`, `ollama`, `groq`, `gemini`, `llm`, `httpx`, `pydantic`, `multi-model`, `routing` |

---

## Features

- **Single HTTP API** — `POST /v1/chat/completions` with OpenAI-style `messages`.
- **`provider`: `auto` | `ollama` | `groq` | `gemini`** — `auto` walks `PROVIDER_PRIORITY` until one succeeds.
- **Resilience** — `asyncio` timeouts per attempt; HTTP errors recorded in `routing.attempts`.
- **Optional auth** — set `ROUTER_API_KEY`; then `Authorization: Bearer …` required for `/v1/*`.
- **Observability** — `X-Request-ID` on every response; structured attempt list for debugging.
- **Tests** — `pytest` + `respx` mocks (no network in CI).

---

## Requirements

- **Python 3.11+**
- **pip** (or another PEP 517 installer) with **editable install** support

---

## Quick start

```bash
git clone <your-fork-or-repo-url>.git
cd llm-router

python3.12 -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate

python -m pip install --upgrade pip
pip install -e ".[dev]"

cp .env.example .env
# Edit .env: add GROQ_API_KEY / GEMINI_API_KEY if you use those providers; run Ollama locally for free inference.

uvicorn llm_router.main:app --reload --host 127.0.0.1 --port 8080
```

- **Interactive docs:** [http://127.0.0.1:8080/docs](http://127.0.0.1:8080/docs)
- **Health:** `GET /health`
- **Defaults & priority:** `GET /v1/providers`

---

## Configuration

Copy `.env.example` to `.env`. Environment variables use **UPPER_SNAKE_CASE** (mapped by `pydantic-settings`).

| Variable | Purpose |
|----------|---------|
| `PROVIDER_PRIORITY` | Comma list for `provider=auto`, e.g. `ollama,groq,gemini` |
| `REQUEST_TIMEOUT_S` | Max seconds per provider attempt |
| `OLLAMA_BASE_URL` | Default `http://127.0.0.1:11434` |
| `OLLAMA_DEFAULT_MODEL` | e.g. `llama3.2` |
| `GROQ_API_KEY` | Optional; [Groq console](https://console.groq.com/) |
| `GROQ_DEFAULT_MODEL` | e.g. `llama-3.3-70b-versatile` |
| `GEMINI_API_KEY` | Optional; [Google AI Studio](https://aistudio.google.com/) |
| `GEMINI_DEFAULT_MODEL` | e.g. `gemini-2.0-flash` |
| `ROUTER_API_KEY` | Optional; if set, `/v1/*` requires `Authorization: Bearer <value>` |

**Never commit `.env`** — it is listed in `.gitignore`.

---

## API overview

### `POST /v1/chat/completions`

JSON body (simplified):

```json
{
  "messages": [{"role": "user", "content": "Hello"}],
  "provider": "auto",
  "model": null,
  "temperature": 0.2,
  "max_tokens": null
}
```

- **`provider: "auto"`** — uses each backend’s **default model** (`model` in the body is ignored for routing; pin a single provider if you need a specific `model` string).
- **`provider: "ollama"`** (or `groq` / `gemini`) — single backend; uses `model` if provided, else that provider’s default.

Successful responses include **`routing.attempts`**: per-provider `ok`, `latency_ms`, `error`, or `skipped_reason` (`not_configured`, etc.).

### `GET /health`

JSON describing which providers are configured and the current priority list.

### `GET /v1/providers`

Exposes default model names and `PROVIDER_PRIORITY` (no secrets).

---

## Example (curl)

**Ollama (local):**

```bash
curl -s http://127.0.0.1:8080/v1/chat/completions \
  -H "Content-Type: application/json" \
  -d '{"messages":[{"role":"user","content":"Say hello in one word."}],"provider":"ollama"}' | jq
```

---

## Architecture

```mermaid
flowchart LR
  Client[Client] --> API[FastAPI]
  API --> Router[route_chat_completion]
  Router --> O[Ollama]
  Router --> G[Groq]
  Router --> M[Gemini]
```

| Path | Role |
|------|------|
| `llm_router/main.py` | App factory, middleware, routes |
| `llm_router/config.py` | Settings from environment |
| `llm_router/schemas.py` | Pydantic request/response models |
| `llm_router/providers/` | Backend-specific HTTP clients |
| `llm_router/routing/router.py` | Fallback orchestration |
| `tests/` | API tests with **respx** |

---

## Development

```bash
ruff check llm_router tests
pytest -q
```

CI (GitHub Actions) runs **Ruff** and **pytest** on Python **3.11** and **3.12** (see `.github/workflows/ci.yml`).

---

## Git hygiene

- `.venv/`, `__pycache__/`, `.env`, and build artifacts are **ignored**.
- Before pushing: `git status` should **not** list `.env` or API keys.
- Prefer **private** visibility until you intend to publish.

---

## License

MIT — see [LICENSE](LICENSE).
