"""Parse a BlazeMeter / JMeter aggregate CSV export into report data."""
from __future__ import annotations


def parse_csv_content(content: str) -> dict:
    lines = content.strip().split("\n")
    if not lines:
        raise ValueError("Empty file")

    h = [c.strip().lower().strip('"') for c in lines[0].split(",")]

    li = next((i for i, x in enumerate(h) if x in ["label", "transaction", "sampler label"]), 0)
    ai = next((i for i, x in enumerate(h) if x in ["average", "avg", "elapsed", "average response time"]), 1)
    si = next((i for i, x in enumerate(h) if x in ["samples", "count", "n", "# samples"]), 2)
    fi = next((i for i, x in enumerate(h) if "error" in x), -1)

    txn_list: list[dict] = []
    scenarios: dict[str, dict] = {}

    for line in lines[1:]:
        cols = [c.strip().strip('"') for c in line.split(",")]
        if len(cols) < 2:
            continue
        label = cols[li] if li < len(cols) else ""
        if not label or label.lower() in ["overall", "total", ""]:
            continue

        avg = float(cols[ai]) if ai < len(cols) else 0
        avg_sec = avg / 1000 if avg > 100 else avg
        samples = int(cols[si]) if si < len(cols) and cols[si].isdigit() else 0
        errors = float(cols[fi].rstrip("%")) if 0 <= fi < len(cols) else 0

        parts = label.split("_")
        scenario = "_".join(parts[:2]) if len(parts) >= 2 else parts[0]

        txn_list.append({"scenario": scenario, "step": label, "avg": round(avg_sec, 2), "samples": samples})
        if scenario not in scenarios:
            scenarios[scenario] = {"samples": 0, "errors": 0}
        scenarios[scenario]["samples"] += samples
        scenarios[scenario]["errors"] += (
            round(errors * samples / 100) if errors <= 100 else int(errors)
        )

    scenario_names = list(scenarios.keys())
    weighted_samples = sum(t["samples"] for t in txn_list)
    overall_avg = (
        round(sum(t["avg"] * t["samples"] for t in txn_list) / weighted_samples, 2)
        if weighted_samples > 0
        else round(sum(t["avg"] for t in txn_list) / len(txn_list), 2) if txn_list else 0
    )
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
        "scenario_config": [
            {"name": sc, "vu": 4, "iterations": 5, "think_time": "—", "ramp_up": "1 min"}
            for sc in scenario_names
        ],
        "avg_response_time": f"{overall_avg}s",
        "error_pct": f"{err_pct}%",
        "error_codes": "No errors found" if err_pct == 0 else "Check detailed errors",
        "duration": "—",
        "duration_per_scenario": "\n".join(f"{sc}: —" for sc in scenario_names),
        "samples_per_scenario": "\n".join(
            f"{sc}: {v['samples']}" for sc, v in scenarios.items()
        ),
        "app_cpu": "—",
        "db_cpu": "—",
        "db_conn": "—",
        "transactions": txn_list,
    }
