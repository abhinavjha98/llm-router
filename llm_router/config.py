"""Environment-backed settings."""

from __future__ import annotations

from functools import lru_cache
from typing import Literal

from pydantic import Field, field_validator
from pydantic_settings import BaseSettings, SettingsConfigDict

ProviderName = Literal["ollama", "groq", "gemini"]


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    router_api_key: str = ""
    provider_priority: str = "ollama,groq,gemini"
    request_timeout_s: float = Field(default=60.0, ge=1.0)

    ollama_base_url: str = "http://127.0.0.1:11434"
    ollama_default_model: str = "llama3.2"

    groq_api_key: str = ""
    groq_default_model: str = "llama-3.3-70b-versatile"

    gemini_api_key: str = ""
    gemini_default_model: str = "gemini-2.0-flash"

    log_level: str = "INFO"

    @field_validator("provider_priority")
    @classmethod
    def normalize_priority(cls, v: str) -> str:
        return ",".join(p.strip().lower() for p in v.split(",") if p.strip())

    def priority_list(self) -> list[ProviderName]:
        allowed = {"ollama", "groq", "gemini"}
        out: list[ProviderName] = []
        for p in self.provider_priority.split(","):
            if p in allowed and p not in out:
                out.append(p)  # type: ignore[arg-type]
        return out or ["ollama"]

    def ollama_configured(self) -> bool:
        return bool(self.ollama_base_url.strip())

    def groq_configured(self) -> bool:
        return bool(self.groq_api_key.strip())

    def gemini_configured(self) -> bool:
        return bool(self.gemini_api_key.strip())


@lru_cache
def get_settings() -> Settings:
    return Settings()
