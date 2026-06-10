from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel
from typing import Optional, List
import httpx
import base64
import csv
import io
import os
import json
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
import tempfile
from datetime import datetime

app = FastAPI(title="BlazeMeter Report Generator API", version="1.0.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

class BlazeCredentials(BaseModel):
    api_key_id: str
    api_secret: str
    master_id: str

class ScenarioConfig(BaseModel):
    name: str
    vu: int
    iterations: int
    think_time: str
    ramp_up: str

class Transaction(BaseModel):
    scenario: str
    step: str
    avg: float

class ManualReportData(BaseModel):
    tool: str = "Load Test / BlazeMeter"
    env: str = "Performance"
    version: str = ""
    load: str = "1X Load"
    total_vu: int = 16
    scenarios: List[str] = []
    scenario_config: List[ScenarioConfig] = []
    avg_response_time: str = ""
    error_pct: str = "0%"
    error_codes: str = "No errors found"
    duration: str = ""
    duration_per_scenario: str = ""
    samples_per_scenario: str = ""
    app_cpu: str = ""
    db_cpu: str = ""
    db_conn: str = ""
    transactions: List[Transaction] = []

def make_creds(key_id: str, secret: str) -> str:
    return base64.b64encode(f"{key_id}:{secret}".encode()).decode()

def format_duration(ms: int) -> str:
    m = round(ms / 60000)
    if m >= 60:
        return f"{m // 60} hour {m % 60} minutes"
    return f"{m} minutes"

def parse_csv_content(content: str) -> dict:
    lines = content.strip().split('\n')
    if not lines:
        raise ValueError("Empty file")
    
    header = lines[0].lower()
    h = [c.strip().lower().strip('"') for c in lines[0].split(',')]
    
    li = next((i for i, x in enumerate(h) if x in ['label','transaction','sampler label']), 0)
    ai = next((i for i, x in enumerate(h) if x in ['average','avg','elapsed','average response time']), 1)
    si = next((i for i, x in enumerate(h) if x in ['samples','count','n','# samples']), 2)
    fi = next((i for i, x in enumerate(h) if 'error' in x), -1)
    
    txn_list = []
    scenarios = {}
    
    for line in lines[1:]:
        cols = [c.strip().strip('"') for c in line.split(',')]
        if len(cols) < 2:
            continue
        label = cols[li] if li < len(cols) else ''
        if not label or label.lower() in ['overall','total','']:
            continue
        
        avg = float(cols[ai]) if ai < len(cols) else 0
        avg_sec = avg / 1000 if avg > 100 else avg
        samples = int(cols[si]) if si < len(cols) and cols[si].isdigit() else 0
        errors = float(cols[fi].rstrip('%')) if fi >= 0 and fi < len(cols) else 0
        
        parts = label.split('_')
        scenario = '_'.join(parts[:2]) if len(parts) >= 2 else parts[0]
        
        txn_list.append({"scenario": scenario, "step": label, "avg": round(avg_sec, 2)})
        if scenario not in scenarios:
            scenarios[scenario] = {"samples": 0, "errors": 0}
        scenarios[scenario]["samples"] += samples
        scenarios[scenario]["errors"] += round(errors * samples / 100) if errors <= 100 else int(errors)
    
    scenario_names = list(scenarios.keys())
    overall_avg = round(sum(t["avg"] for t in txn_list) / len(txn_list), 2) if txn_list else 0
    total_samples = sum(v["samples"] for v in scenarios.values())
    total_errors = sum(v["errors"] for v in scenarios.values())
    err_pct = round((total_errors / total_samples) * 100, 1) if total_samples > 0 else 0
    
    return {
        "tool": "Load Test / BlazeMeter",
        "env": "Performance",
        "version": "—",
        "load": "1X Load",
        "total_vu": len(scenario_names) * 4,
        "scenarios": scenario_names,
        "scenario_config": [{"name": sc, "vu": 4, "iterations": 5, "think_time": "—", "ramp_up": "1 min"} for sc in scenario_names],
        "avg_response_time": f"{overall_avg}s",
        "error_pct": f"{err_pct}%",
        "error_codes": "No errors found" if err_pct == 0 else "Check detailed errors",
        "duration": "—",
        "duration_per_scenario": "\n".join(f"{sc}: —" for sc in scenario_names),
        "samples_per_scenario": "\n".join(f"{sc}: {v['samples']}" for sc, v in scenarios.items()),
        "app_cpu": "—", "db_cpu": "—", "db_conn": "—",
        "transactions": txn_list
    }

def build_excel(data: dict) -> str:
    wb = openpyxl.Workbook()
    
    ORANGE = "F97316"
    LIGHT_ORANGE = "FFF7ED"
    GREEN_HEADER = "6B9E4A"
    LIGHT_GREEN = "F0F7E8"
    RED_FILL = "FEE2E2"
    RED_TEXT = "991B1B"
    WHITE = "FFFFFF"
    DARK = "1E1E2E"
    GRAY_BG = "F8F9FA"

    def header_font(color="FFFFFF", bold=True, size=11):
        return Font(bold=bold, color=color, size=size, name="Calibri")

    def cell_font(bold=False, color="1E1E2E", size=10):
        return Font(bold=bold, color=color, size=size, name="Calibri")

    def fill(hex_color):
        return PatternFill("solid", fgColor=hex_color)

    def border():
        s = Side(style="thin", color="D1D5DB")
        return Border(left=s, right=s, top=s, bottom=s)

    def wrap_align(horizontal="left"):
        return Alignment(wrap_text=True, vertical="top", horizontal=horizontal)

    ws1 = wb.active
    ws1.title = "Load Test Configuration"

    ws1.merge_cells("A1:E1")
    ws1["A1"] = "Load Test Configuration"
    ws1["A1"].font = Font(bold=True, size=14, color=WHITE, name="Calibri")
    ws1["A1"].fill = fill(ORANGE)
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 32

    config_rows = [
        ("Test Type / Test Tool", data.get("tool", "")),
        ("Environment", data.get("env", "")),
        ("Version Under Test", data.get("version", "")),
        ("Load Level", data.get("load", "")),
        ("Total Virtual Users", str(data.get("total_vu", ""))),
        ("Scenario Description", "\n".join(data.get("scenarios", []))),
    ]

    for i, (label, value) in enumerate(config_rows, start=2):
        ws1[f"A{i}"] = label
        ws1[f"A{i}"].font = header_font(color="2D3748", bold=True, size=10)
        ws1[f"A{i}"].fill = fill(LIGHT_GREEN)
        ws1[f"A{i}"].border = border()
        ws1[f"A{i}"].alignment = wrap_align()
        ws1.merge_cells(f"B{i}:E{i}")
        ws1[f"B{i}"] = value
        ws1[f"B{i}"].font = cell_font()
        ws1[f"B{i}"].border = border()
        ws1[f"B{i}"].alignment = wrap_align()
        ws1.row_dimensions[i].height = 40 if label == "Scenario Description" else 22

    header_row = len(config_rows) + 2
    ws1[f"A{header_row}"] = "Scenario Configuration"
    ws1[f"A{header_row}"].font = header_font(color="2D3748", bold=True, size=10)
    ws1[f"A{header_row}"].fill = fill(LIGHT_GREEN)
    ws1[f"A{header_row}"].border = border()
    ws1[f"A{header_row}"].alignment = wrap_align()

    col_headers = ["", "Number Of Virtual Users", "Number Of Iterations", "Think Time", "Ramp Up"]
    for col, h in enumerate(col_headers, start=1):
        cell = ws1.cell(row=header_row, column=col, value=h)
        if col > 1:
            cell.font = header_font(color=WHITE, size=10)
            cell.fill = fill(GREEN_HEADER)
            cell.border = border()
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1.row_dimensions[header_row].height = 28

    for sc in data.get("scenario_config", []):
        header_row += 1
        row_data = [sc.get("name",""), sc.get("vu",""), sc.get("iterations",""), sc.get("think_time",""), sc.get("ramp_up","")]
        for col, val in enumerate(row_data, start=1):
            cell = ws1.cell(row=header_row, column=col, value=val)
            cell.font = cell_font()
            cell.fill = fill(GRAY_BG if header_row % 2 == 0 else WHITE)
            cell.border = border()
            cell.alignment = Alignment(horizontal="center" if col > 1 else "left", vertical="center")
        ws1.row_dimensions[header_row].height = 20

    ws1.column_dimensions["A"].width = 28
    for col in ["B","C","D","E"]:
        ws1.column_dimensions[col].width = 22

    ws2 = wb.create_sheet("Observations")
    ws2.merge_cells("A1:E1")
    ws2["A1"] = "Observations"
    ws2["A1"].font = Font(bold=True, size=14, color=WHITE, name="Calibri")
    ws2["A1"].fill = fill(ORANGE)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 32

    obs_rows = [
        (3, "Average Response Time", data.get("avg_response_time", ""), None),
        (4, "Test Duration (target 60 mins.)", f"Overall: {data.get('duration','')}\n{data.get('duration_per_scenario','')}", None),
        (5, "Number Of Samples per Scenario", data.get("samples_per_scenario", ""), None),
        (8, "Error Percentage", f"Overall: {data.get('error_pct','')}\n" + "\n".join(f"{sc}: 0 %" for sc in data.get("scenarios", [])), None),
        (9, "Error Codes", data.get("error_codes", "No errors found"), None),
    ]

    for row_num, label, value, _ in obs_rows:
        ws2[f"A{row_num}"] = label
        ws2[f"A{row_num}"].font = header_font(color="2D3748", bold=True, size=10)
        ws2[f"A{row_num}"].fill = fill(LIGHT_GREEN)
        ws2[f"A{row_num}"].border = border()
        ws2[f"A{row_num}"].alignment = wrap_align()
        ws2.merge_cells(f"B{row_num}:E{row_num}")
        ws2[f"B{row_num}"] = value
        ws2[f"B{row_num}"].font = cell_font()
        ws2[f"B{row_num}"].border = border()
        ws2[f"B{row_num}"].alignment = wrap_align()
        ws2.row_dimensions[row_num].height = 60 if "\n" in str(value) else 22

    ws2[f"A6"] = "Mendix Metrics (Peak):"
    ws2[f"A6"].font = header_font(color="2D3748", bold=True, size=10)
    ws2[f"A6"].fill = fill(LIGHT_GREEN)
    ws2[f"A6"].border = border()
    ws2[f"A6"].alignment = wrap_align()
    ws2.row_dimensions[6].height = 22
    ws2.row_dimensions[7].height = 22

    for col, (hdr, val) in enumerate(zip(
        ["Application CPU Utilization", "Database CPU Utilization", "Number Of Database Connections"],
        [data.get("app_cpu","—"), data.get("db_cpu","—"), data.get("db_conn","—")]
    ), start=2):
        ws2.cell(6, col, hdr).font = header_font(color=WHITE, size=10)
        ws2.cell(6, col).fill = fill(GREEN_HEADER)
        ws2.cell(6, col).border = border()
        ws2.cell(6, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws2.cell(7, col, val).font = cell_font()
        ws2.cell(7, col).border = border()
        ws2.cell(7, col).alignment = Alignment(horizontal="center", vertical="center")

    ws2.column_dimensions["A"].width = 28
    for col in ["B","C","D","E"]:
        ws2.column_dimensions[col].width = 22

    ws3 = wb.create_sheet("Detailed Response Time")
    ws3.merge_cells("A1:C1")
    ws3["A1"] = "Detailed Response Time [Secs.]"
    ws3["A1"].font = Font(bold=True, size=14, color=WHITE, name="Calibri")
    ws3["A1"].fill = fill(ORANGE)
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 32

    for col, hdr in enumerate(["Scenario Name", "Test Step", "Average Response Time"], start=1):
        c = ws3.cell(2, col, hdr)
        c.font = header_font(color=WHITE, size=10)
        c.fill = fill(GREEN_HEADER)
        c.border = border()
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[2].height = 24

    current_scenario = None
    for i, txn in enumerate(data.get("transactions", []), start=3):
        scenario_name = txn.get("scenario", "") if txn.get("scenario") != current_scenario else ""
        if txn.get("scenario") != current_scenario:
            current_scenario = txn.get("scenario")
        avg = float(txn.get("avg", 0))
        is_slow = avg > 5

        row_fill = fill(RED_FILL) if is_slow else fill(GRAY_BG if i % 2 == 0 else WHITE)

        ws3.cell(i, 1, scenario_name).font = cell_font(bold=bool(scenario_name))
        ws3.cell(i, 1).fill = row_fill
        ws3.cell(i, 1).border = border()
        ws3.cell(i, 2, txn.get("step", "")).font = cell_font()
        ws3.cell(i, 2).fill = row_fill
        ws3.cell(i, 2).border = border()
        ws3.cell(i, 3, avg).font = Font(bold=is_slow, color=RED_TEXT if is_slow else "1E1E2E", size=10, name="Calibri")
        ws3.cell(i, 3).fill = row_fill
        ws3.cell(i, 3).border = border()
        ws3.cell(i, 3).alignment = Alignment(horizontal="center")
        ws3.row_dimensions[i].height = 18

    above5 = [t for t in data.get("transactions", []) if float(t.get("avg", 0)) > 5]
    if above5:
        gap = len(data.get("transactions", [])) + 4
        ws3.merge_cells(f"A{gap}:C{gap}")
        ws3[f"A{gap}"] = "Transactions above 5 sec."
        ws3[f"A{gap}"].font = Font(bold=True, size=12, color=WHITE, name="Calibri")
        ws3[f"A{gap}"].fill = fill("EF4444")
        ws3[f"A{gap}"].alignment = Alignment(horizontal="center", vertical="center")
        ws3.row_dimensions[gap].height = 26

        for col, hdr in enumerate(["Scenario Name", "Test Step", "Average Response Time"], start=1):
            c = ws3.cell(gap+1, col, hdr)
            c.font = header_font(color=WHITE, size=10)
            c.fill = fill("DC2626")
            c.border = border()
            c.alignment = Alignment(horizontal="center")

        for j, txn in enumerate(above5, start=gap+2):
            ws3.cell(j, 1, txn.get("scenario","")).font = cell_font()
            ws3.cell(j, 1).fill = fill(RED_FILL)
            ws3.cell(j, 1).border = border()
            ws3.cell(j, 2, txn.get("step","")).font = cell_font()
            ws3.cell(j, 2).fill = fill(RED_FILL)
            ws3.cell(j, 2).border = border()
            ws3.cell(j, 3, float(txn.get("avg",0))).font = Font(bold=True, color=RED_TEXT, size=10, name="Calibri")
            ws3.cell(j, 3).fill = fill(RED_FILL)
            ws3.cell(j, 3).border = border()
            ws3.cell(j, 3).alignment = Alignment(horizontal="center")

    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 40
    ws3.column_dimensions["C"].width = 22

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    wb.save(tmp.name)
    return tmp.name

@app.get("/")
def root():
    return {"message": "BlazeMeter Report Generator API", "version": "1.0.0", "docs": "/docs"}

@app.get("/health")
def health():
    return {"status": "ok", "timestamp": datetime.utcnow().isoformat()}

@app.post("/api/fetch-blazemeter")
async def fetch_blazemeter(creds: BlazeCredentials):
    auth = make_creds(creds.api_key_id, creds.api_secret)
    headers = {"Authorization": f"Basic {auth}", "Content-Type": "application/json"}
    base = "https://a.blazemeter.com/api/v4"
    
    async with httpx.AsyncClient(timeout=30) as client:
        try:
            summary_r = await client.get(f"{base}/data/masters/{creds.master_id}/reports/main/summary", headers=headers)
            if summary_r.status_code == 401:
                raise HTTPException(401, "Invalid API credentials")
            if summary_r.status_code == 404:
                raise HTTPException(404, "Master ID not found")
            summary_r.raise_for_status()
            summary = summary_r.json()

            txn_r = await client.get(f"{base}/data/masters/{creds.master_id}/reports/hits/transactions", headers=headers)
            txns = txn_r.json() if txn_r.status_code == 200 else {"result": []}

            master_r = await client.get(f"{base}/masters/{creds.master_id}", headers=headers)
            master = master_r.json() if master_r.status_code == 200 else {"result": {}}

        except httpx.TimeoutException:
            raise HTTPException(504, "BlazeMeter API timed out")
        except HTTPException:
            raise
        except Exception as e:
            raise HTTPException(500, f"API error: {str(e)}")

    s = summary.get("result", {})
    items = txns.get("result", {})
    if isinstance(items, dict):
        items = items.get("data", [])
    
    txn_list = []
    scenarios = {}
    for item in (items if isinstance(items, list) else []):
        lb = item.get("lb") or item.get("labelName", "")
        avg = round(float(item.get("avg", item.get("avgResponseTime", 0))) / 1000, 2)
        n = item.get("n", item.get("samplesCount", 0))
        parts = lb.split("_")
        scenario = "_".join(parts[:2]) if len(parts) >= 2 else parts[0]
        txn_list.append({"scenario": scenario, "step": lb, "avg": avg})
        if scenario not in scenarios:
            scenarios[scenario] = {"samples": 0, "errors": 0}
        scenarios[scenario]["samples"] += n
        scenarios[scenario]["errors"] += item.get("fail", 0)

    scenario_names = list(scenarios.keys())
    total_vu = s.get("users", 16)
    overall_avg = round(sum(t["avg"] for t in txn_list) / len(txn_list), 2) if txn_list else 0
    total_samples = sum(v["samples"] for v in scenarios.values())
    total_errors = sum(v["errors"] for v in scenarios.values())
    err_pct = round((total_errors / total_samples) * 100, 1) if total_samples > 0 else 0

    data = {
        "tool": "Load Test / BlazeMeter",
        "env": "Performance",
        "version": master.get("result", {}).get("note", "—"),
        "load": "1X Load",
        "total_vu": total_vu,
        "scenarios": scenario_names,
        "scenario_config": [{"name": sc, "vu": max(1, total_vu // max(len(scenario_names), 1)), "iterations": 5, "think_time": "—", "ramp_up": "1 min"} for sc in scenario_names],
        "avg_response_time": f"{overall_avg}s",
        "error_pct": f"{err_pct}%",
        "error_codes": "No errors found" if err_pct == 0 else "Check detailed errors",
        "duration": format_duration(s.get("duration", 0)) if s.get("duration") else "—",
        "duration_per_scenario": "\n".join(f"{sc}: —" for sc in scenario_names),
        "samples_per_scenario": "\n".join(f"{sc}: {v['samples']}" for sc, v in scenarios.items()),
        "app_cpu": "—", "db_cpu": "—", "db_conn": "—",
        "transactions": txn_list
    }
    return {"success": True, "data": data}

@app.post("/api/parse-csv")
async def parse_csv(file: UploadFile = File(...)):
    content = await file.read()
    try:
        text = content.decode("utf-8")
    except:
        text = content.decode("latin-1")
    try:
        data = parse_csv_content(text)
        return {"success": True, "data": data}
    except Exception as e:
        raise HTTPException(400, f"CSV parse error: {str(e)}")

@app.post("/api/generate-report")
async def generate_report(data: dict):
    try:
        path = build_excel(data)
        return FileResponse(
            path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename="performance_test_report.xlsx",
            headers={"Content-Disposition": "attachment; filename=performance_test_report.xlsx"}
        )
    except Exception as e:
        raise HTTPException(500, f"Excel generation error: {str(e)}")

@app.post("/api/full-pipeline")
async def full_pipeline(creds: BlazeCredentials):
    result = await fetch_blazemeter(creds)
    data = result["data"]
    path = build_excel(data)
    return FileResponse(
        path,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename="performance_test_report.xlsx"
    )
