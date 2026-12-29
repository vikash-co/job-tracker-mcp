"""Settings from ``JOB_TRACKER_*`` environment variables."""

from pathlib import Path

from pydantic import Field
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_prefix="JOB_TRACKER_")

    file: Path
    sheet: str = "Applied Log"
    allow_writes: bool = False
    backups: int = Field(default=10, ge=1, le=100)
    max_file_mb: int = Field(default=20, ge=1, le=200)
