"""Endpoint that renders report data into a downloadable XLSX."""
from __future__ import annotations

from fastapi import APIRouter, HTTPException
from fastapi.responses import FileResponse

from app.services.excel import build_excel

router = APIRouter(prefix="/api", tags=["report"])


@router.post("/generate-report")
async def generate_report(data: dict):
    try:
        path = build_excel(data)
    except Exception as e:  # noqa: BLE001 - report generation failures as 500
        raise HTTPException(500, f"Excel generation error: {str(e)}")
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="performance_test_report.xlsx",
        headers={"Content-Disposition": "attachment; filename=performance_test_report.xlsx"},
    )
