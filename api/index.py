"""Vercel serverless entrypoint.

Vercel's ``@vercel/python`` runtime detects the module-level ``app`` ASGI
object and serves it. The path insert guarantees the project root is importable
so ``app`` package resolves regardless of the function's working directory.
"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from app.main import app  # noqa: E402

__all__ = ["app"]
