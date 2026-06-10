"""Application configuration.

Values are read from environment variables so the same code runs locally and on
Vercel. Copy ``.env.example`` to ``.env`` for local overrides.
"""
from __future__ import annotations

import os
from pathlib import Path

# Project root (the directory that contains ``app/``, ``frontend/``, etc.).
BASE_DIR = Path(__file__).resolve().parent.parent


class Settings:
    APP_NAME: str = os.getenv("APP_NAME", "BlazeMeter Report Generator API")
    APP_VERSION: str = os.getenv("APP_VERSION", "1.0.0")

    # BlazeMeter API.
    BLAZEMETER_BASE_URL: str = os.getenv(
        "BLAZEMETER_BASE_URL", "https://a.blazemeter.com/api/v4"
    )
    HTTP_TIMEOUT: float = float(os.getenv("HTTP_TIMEOUT", "30"))

    # CORS — comma-separated list of allowed origins ("*" allows all).
    CORS_ORIGINS: list[str] = os.getenv("CORS_ORIGINS", "*").split(",")

    # Where the frontend lives, served at "/".
    FRONTEND_DIR: Path = BASE_DIR / "frontend"


settings = Settings()
