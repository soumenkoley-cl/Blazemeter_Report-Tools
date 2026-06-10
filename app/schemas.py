"""Pydantic request/response models."""
from __future__ import annotations

from typing import List

from pydantic import BaseModel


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
