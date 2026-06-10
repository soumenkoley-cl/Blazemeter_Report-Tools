"""Endpoints that pull data straight from BlazeMeter."""
from __future__ import annotations

from fastapi import APIRouter
from fastapi.responses import FileResponse

from app.schemas import BlazeCredentials
from app.services.blazemeter import fetch_report_data
from app.services.excel import build_excel

router = APIRouter(prefix="/api", tags=["blazemeter"])


@router.post("/fetch-blazemeter")
async def fetch_blazemeter(creds: BlazeCredentials):
    data = await fetch_report_data(creds)
    return {"success": True, "data": data}


@router.post("/full-pipeline")
async def full_pipeline(creds: BlazeCredentials):
    data = await fetch_report_data(creds)
    path = build_excel(data)
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="performance_test_report.xlsx",
    )
