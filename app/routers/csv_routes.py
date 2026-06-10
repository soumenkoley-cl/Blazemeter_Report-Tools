"""Endpoint that turns an uploaded CSV export into report data."""
from __future__ import annotations

from fastapi import APIRouter, File, HTTPException, UploadFile

from app.services.csv_parser import parse_csv_content

router = APIRouter(prefix="/api", tags=["csv"])


@router.post("/parse-csv")
async def parse_csv(file: UploadFile = File(...)):
    content = await file.read()
    try:
        text = content.decode("utf-8")
    except UnicodeDecodeError:
        text = content.decode("latin-1")
    try:
        data = parse_csv_content(text)
        return {"success": True, "data": data}
    except Exception as e:  # noqa: BLE001 - report parse failures as 400
        raise HTTPException(400, f"CSV parse error: {str(e)}")
