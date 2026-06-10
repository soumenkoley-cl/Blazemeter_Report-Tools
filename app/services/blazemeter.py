"""Fetch and transform results from the BlazeMeter API."""
from __future__ import annotations

import base64

import httpx
from fastapi import HTTPException

from app.config import settings
from app.schemas import BlazeCredentials


def make_creds(key_id: str, secret: str) -> str:
    """Build the HTTP Basic auth token BlazeMeter expects."""
    return base64.b64encode(f"{key_id}:{secret}".encode()).decode()


def format_duration(ms: int) -> str:
    m = round(ms / 60000)
    if m >= 60:
        return f"{m // 60} hour {m % 60} minutes"
    return f"{m} minutes"


async def fetch_report_data(creds: BlazeCredentials) -> dict:
    """Call the BlazeMeter API and normalize the result into report data.

    Raises ``HTTPException`` for auth / not-found / timeout / upstream errors.
    """
    auth = make_creds(creds.api_key_id, creds.api_secret)
    headers = {"Authorization": f"Basic {auth}", "Content-Type": "application/json"}
    base = settings.BLAZEMETER_BASE_URL

    async with httpx.AsyncClient(timeout=settings.HTTP_TIMEOUT) as client:
        try:
            summary_r = await client.get(
                f"{base}/data/masters/{creds.master_id}/reports/main/summary", headers=headers
            )
            if summary_r.status_code == 401:
                raise HTTPException(401, "Invalid API credentials")
            if summary_r.status_code == 404:
                raise HTTPException(404, "Master ID not found")
            summary_r.raise_for_status()
            summary = summary_r.json()

            txn_r = await client.get(
                f"{base}/data/masters/{creds.master_id}/reports/hits/transactions", headers=headers
            )
            txns = txn_r.json() if txn_r.status_code == 200 else {"result": []}

            master_r = await client.get(f"{base}/masters/{creds.master_id}", headers=headers)
            master = master_r.json() if master_r.status_code == 200 else {"result": {}}

        except httpx.TimeoutException:
            raise HTTPException(504, "BlazeMeter API timed out")
        except HTTPException:
            raise
        except Exception as e:  # noqa: BLE001 - surface upstream errors to caller
            raise HTTPException(500, f"API error: {str(e)}")

    s = summary.get("result", {})
    items = txns.get("result", {})
    if isinstance(items, dict):
        items = items.get("data", [])

    txn_list: list[dict] = []
    scenarios: dict[str, dict] = {}
    for item in items if isinstance(items, list) else []:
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

    return {
        "tool": "Load Test / BlazeMeter",
        "env": "Performance",
        "version": master.get("result", {}).get("note", "—"),
        "load": "1X Load",
        "total_vu": total_vu,
        "scenarios": scenario_names,
        "scenario_config": [
            {
                "name": sc,
                "vu": max(1, total_vu // max(len(scenario_names), 1)),
                "iterations": 5,
                "think_time": "—",
                "ramp_up": "1 min",
            }
            for sc in scenario_names
        ],
        "avg_response_time": f"{overall_avg}s",
        "error_pct": f"{err_pct}%",
        "error_codes": "No errors found" if err_pct == 0 else "Check detailed errors",
        "duration": format_duration(s.get("duration", 0)) if s.get("duration") else "—",
        "duration_per_scenario": "\n".join(f"{sc}: —" for sc in scenario_names),
        "samples_per_scenario": "\n".join(
            f"{sc}: {v['samples']}" for sc, v in scenarios.items()
        ),
        "app_cpu": "—",
        "db_cpu": "—",
        "db_conn": "—",
        "transactions": txn_list,
    }
