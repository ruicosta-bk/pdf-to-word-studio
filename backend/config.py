from functools import lru_cache
from pathlib import Path
import tempfile
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    gemini_api_key: str = ""
    openai_api_key: str = ""
    max_file_size_mb: int = 25
    max_pages: int = 50
    job_ttl_seconds: int = 900
    rate_limit_per_minute: int = 20
    allow_local_llm_url: bool = False
    ai_concurrency: int = 3
    temp_dir: str = str(Path(tempfile.gettempdir()) / "pdf_to_word_studio")

    @property
    def max_file_size_bytes(self) -> int:
        return self.max_file_size_mb * 1024 * 1024


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    return Settings()
