"""Build the formatted multi-sheet XLSX performance report."""
from __future__ import annotations

import tempfile

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


def build_excel(data: dict) -> str:
    """Render ``data`` into an .xlsx file and return its temp path."""
    wb = openpyxl.Workbook()

    ORANGE = "F97316"
    GREEN_HEADER = "6B9E4A"
    LIGHT_GREEN = "F0F7E8"
    RED_FILL = "FEE2E2"
    RED_TEXT = "991B1B"
    WHITE = "FFFFFF"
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

    # ------------------------------------------------------------------ Sheet 1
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
        row_data = [
            sc.get("name", ""),
            sc.get("vu", ""),
            sc.get("iterations", ""),
            sc.get("think_time", ""),
            sc.get("ramp_up", ""),
        ]
        for col, val in enumerate(row_data, start=1):
            cell = ws1.cell(row=header_row, column=col, value=val)
            cell.font = cell_font()
            cell.fill = fill(GRAY_BG if header_row % 2 == 0 else WHITE)
            cell.border = border()
            cell.alignment = Alignment(
                horizontal="center" if col > 1 else "left", vertical="center"
            )
        ws1.row_dimensions[header_row].height = 20

    ws1.column_dimensions["A"].width = 28
    for col in ["B", "C", "D", "E"]:
        ws1.column_dimensions[col].width = 22

    # ------------------------------------------------------------------ Sheet 2
    ws2 = wb.create_sheet("Observations")
    ws2.merge_cells("A1:E1")
    ws2["A1"] = "Observations"
    ws2["A1"].font = Font(bold=True, size=14, color=WHITE, name="Calibri")
    ws2["A1"].fill = fill(ORANGE)
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 32

    obs_rows = [
        (3, "Average Response Time", data.get("avg_response_time", "")),
        (
            4,
            "Test Duration (target 60 mins.)",
            f"Overall: {data.get('duration', '')}\n{data.get('duration_per_scenario', '')}",
        ),
        (5, "Number Of Samples per Scenario", data.get("samples_per_scenario", "")),
        (
            8,
            "Error Percentage",
            f"Overall: {data.get('error_pct', '')}\n"
            + "\n".join(f"{sc}: 0 %" for sc in data.get("scenarios", [])),
        ),
        (9, "Error Codes", data.get("error_codes", "No errors found")),
    ]

    for row_num, label, value in obs_rows:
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

    ws2["A6"] = "Mendix Metrics (Peak):"
    ws2["A6"].font = header_font(color="2D3748", bold=True, size=10)
    ws2["A6"].fill = fill(LIGHT_GREEN)
    ws2["A6"].border = border()
    ws2["A6"].alignment = wrap_align()
    ws2.row_dimensions[6].height = 22
    ws2.row_dimensions[7].height = 22

    for col, (hdr, val) in enumerate(
        zip(
            ["Application CPU Utilization", "Database CPU Utilization", "Number Of Database Connections"],
            [data.get("app_cpu", "—"), data.get("db_cpu", "—"), data.get("db_conn", "—")],
        ),
        start=2,
    ):
        ws2.cell(6, col, hdr).font = header_font(color=WHITE, size=10)
        ws2.cell(6, col).fill = fill(GREEN_HEADER)
        ws2.cell(6, col).border = border()
        ws2.cell(6, col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws2.cell(7, col, val).font = cell_font()
        ws2.cell(7, col).border = border()
        ws2.cell(7, col).alignment = Alignment(horizontal="center", vertical="center")

    ws2.column_dimensions["A"].width = 28
    for col in ["B", "C", "D", "E"]:
        ws2.column_dimensions[col].width = 22

    # ------------------------------------------------------------------ Sheet 3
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
        ws3.cell(i, 3, avg).font = Font(
            bold=is_slow, color=RED_TEXT if is_slow else "1E1E2E", size=10, name="Calibri"
        )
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
            c = ws3.cell(gap + 1, col, hdr)
            c.font = header_font(color=WHITE, size=10)
            c.fill = fill("DC2626")
            c.border = border()
            c.alignment = Alignment(horizontal="center")

        for j, txn in enumerate(above5, start=gap + 2):
            ws3.cell(j, 1, txn.get("scenario", "")).font = cell_font()
            ws3.cell(j, 1).fill = fill(RED_FILL)
            ws3.cell(j, 1).border = border()
            ws3.cell(j, 2, txn.get("step", "")).font = cell_font()
            ws3.cell(j, 2).fill = fill(RED_FILL)
            ws3.cell(j, 2).border = border()
            ws3.cell(j, 3, float(txn.get("avg", 0))).font = Font(
                bold=True, color=RED_TEXT, size=10, name="Calibri"
            )
            ws3.cell(j, 3).fill = fill(RED_FILL)
            ws3.cell(j, 3).border = border()
            ws3.cell(j, 3).alignment = Alignment(horizontal="center")

    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 40
    ws3.column_dimensions["C"].width = 22

    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx")
    wb.save(tmp.name)
    return tmp.name
