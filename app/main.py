"""FastAPI application factory.

Importable as ``app.main:app`` for local uvicorn runs and from
``api/index.py`` for the Vercel serverless deployment.
"""
from __future__ import annotations

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse

from app.config import settings
from app.routers import blazemeter, csv_routes, health, report


def create_app() -> FastAPI:
    app = FastAPI(title=settings.APP_NAME, version=settings.APP_VERSION)

    app.add_middleware(
        CORSMiddleware,
        allow_origins=settings.CORS_ORIGINS,
        allow_credentials=True,
        allow_methods=["*"],
        allow_headers=["*"],
    )

    app.include_router(health.router)
    app.include_router(blazemeter.router)
    app.include_router(csv_routes.router)
    app.include_router(report.router)

    @app.get("/", response_class=HTMLResponse, include_in_schema=False)
    def index():
        """Serve the bundled frontend (used for local dev; Vercel serves it statically)."""
        index_file = settings.FRONTEND_DIR / "index.html"
        if index_file.exists():
            return HTMLResponse(index_file.read_text(encoding="utf-8"))
        return JSONResponse(
            {"message": settings.APP_NAME, "version": settings.APP_VERSION, "docs": "/docs"}
        )

    return app


app = create_app()
