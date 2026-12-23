from __future__ import annotations

import shutil
import subprocess
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from analysis.build_model import OUT, build_model

ROOT = Path(__file__).resolve().parents[1]


def _recalculate_copy(source: Path, destination: Path) -> Path:
    destination.parent.mkdir(parents=True, exist_ok=True)
    if source.resolve() != destination.resolve():
        shutil.copy2(source, destination)
    office = shutil.which("soffice") or shutil.which("libreoffice")
    if not office and __import__("os").name == "nt":
        office = next((str(p) for p in (Path(r"C:\Program Files\LibreOffice\program\soffice.exe"), Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe")) if p.exists()), None)
    if office:
        out_dir = destination.parent / "libreoffice-out"
        out_dir.mkdir(exist_ok=True)
        converted = out_dir / destination.name
        result = subprocess.run([office, "--headless", "--convert-to", "xlsx", "--outdir", str(out_dir), str(destination)], capture_output=True, text=True, timeout=120)
        if result.returncode == 0 and converted.exists():
            shutil.copy2(converted, destination)
            return destination
    powershell = shutil.which("powershell") or shutil.which("pwsh")
    if powershell:
        quoted = str(destination.resolve()).replace("'", "''")
        script = ("$ErrorActionPreference='Stop'; $e=New-Object -ComObject Excel.Application; "
                  "$e.Visible=$false; $e.DisplayAlerts=$false; try { "
                  f"$w=$e.Workbooks.Open('{quoted}',0,$false); $w.ForceFullCalculation=$true; "
                  "$e.CalculateFullRebuild(); $w.Save(); $w.Close($true) "
                  "} finally { $e.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($e) | Out-Null }")
        result = subprocess.run([powershell, "-NoProfile", "-Command", script], capture_output=True, text=True, timeout=180)
        if result.returncode == 0:
            return destination
    pytest.skip("Workbook could not be recalculated with LibreOffice or Excel COM")


@pytest.fixture(scope="module")
def recalculated_workbook(tmp_path_factory):
    destination = tmp_path_factory.mktemp("recalculated") / "cdd_model.xlsx"
    source = build_model(destination)
    return _recalculate_copy(source, destination)


def test_workbook_structure_sources_and_styles(recalculated_workbook):
    formulas = load_workbook(recalculated_workbook, data_only=False)
    data = load_workbook(recalculated_workbook, data_only=True)
    assert formulas.sheetnames == ["README", "Sources", "Sources_Peers", "Assumptions", "Sizing_TopDown", "Reconciliation", "Forecast", "Checks", "Sources_Target", "Sources_Target_PnL", "Sources_SKU", "Sources_Other", "Peers", "Segments", "Target", "RightToWin", "Sources_Promo", "Promo_Summary", "Sources_Panel", "Value_Bridge", "Risks"]
    assert formulas["Sources_Peers"].max_row == len(pd.read_csv(ROOT / "data/public/listed_peers.csv")) + 1
    assert formulas["Assumptions"]["B9"].value == .25
    assert formulas["Assumptions"]["I1"].value == "MY proxy sensitivity ±25%"
    assert formulas["Assumptions"]["L8"].value.startswith("=")
    assert formulas["Sizing_TopDown"]["D2"].value.startswith("=")
    assert formulas["Sizing_TopDown"]["F2"].value.startswith("=")
    assert all(cell.font.name == "Calibri" for ws in formulas.worksheets for row in ws.iter_rows() for cell in row if cell.has_style)
    assert formulas["Sources"]["A1"].font.color.type == "rgb" and formulas["Sources"]["A1"].font.color.rgb.endswith("FFFFFF")
    assert formulas["Sources_Peers"]["A1"].font.color.type == "rgb" and formulas["Sources_Peers"]["A1"].font.color.rgb.endswith("FFFFFF")
    assert data["Reconciliation"]["D3"].value == pytest.approx(1445.071)
    assert formulas["Sources_Target"]["A1"].value == "SYNTHETIC – simulated target"
    assert formulas["Sources_SKU"]["A1"].value == "SYNTHETIC – simulated target"
    rec = formulas["Reconciliation"]
    farm_row = next(r for r in range(3, 10) if rec.cell(r, 1).value == "Farm Fresh")
    assert rec.cell(farm_row, 5).value == "not disclosed; total used"
    coverage_header = next(r for r in range(1, rec.max_row + 1) if rec.cell(r, 1).value == "Coverage by category")
    assert rec.cell(coverage_header + 1, 4).number_format == "0.0%"
    assert rec["F3"].number_format == "0.0%"


def test_malaysia_2023_geometric_mean_uses_2022_and_2024_ids(recalculated_workbook):
    wb = load_workbook(recalculated_workbook, data_only=False)
    ws = wb["Sizing_TopDown"]
    spend_col = next(c.column for c in ws[1] if c.value == "Monthly spend per household (LCU)")
    row = next(r for r in range(2, ws.max_row + 1) if ws.cell(r, 1).value == "MY" and ws.cell(r, 2).value == 2023)
    formula = ws.cell(row, spend_col).value
    assert formula.startswith("=SQRT((")
    assert "Sources!E" in formula and "Assumptions!B" in formula
    values = load_workbook(recalculated_workbook, data_only=True)["Checks"]
    check_row = next(r for r in range(2, values.max_row + 1) if values.cell(r, 1).value == "MY 2023 local currency m")
    assert values.cell(check_row, 2).value == pytest.approx(21200.9, rel=.001)


def test_forecast_rates_are_live_and_2030_checks_are_sheet_linked(recalculated_workbook):
    wb = load_workbook(recalculated_workbook, data_only=False)
    ass = wb["Assumptions"]
    for r in range(2, ass.max_row + 1):
        label, value = ass.cell(r, 1).value, ass.cell(r, 2).value
        if label and any(term in str(label) for term in ("volume base", "volume low", "volume high", "price base", "price high")):
            assert isinstance(value, str) and value.startswith("=")
    forecast = wb["Forecast"]
    assert forecast["C2"].value.startswith("=Assumptions!")
    assert forecast["D2"].value.startswith("=Assumptions!")
    checks = wb["Checks"]
    for r in range(2, checks.max_row + 1):
        if "2030" in str(checks.cell(r, 1).value):
            assert checks.cell(r, 2).value.startswith("=Forecast!")


def test_peer_reconciliation_links_source_rows_and_coverage(recalculated_workbook):
    formulas = load_workbook(recalculated_workbook, data_only=False)
    values = load_workbook(recalculated_workbook, data_only=True)
    rec = formulas["Reconciliation"]
    assert "Sources_Peers" in rec["D3"].value
    assert all(isinstance(rec.cell(r, 4).value, str) and rec.cell(r, 4).value.startswith("=") for r in range(3, 10))
    data = values["Reconciliation"]
    observed = {data.cell(r, 1).value: data.cell(r, 4).value for r in range(12, 16)}
    assert observed["dairy"] == pytest.approx(.654, abs=.001)
    assert observed["snacks_confectionery"] == pytest.approx(.351, abs=.001)
    assert observed["noodles_convenience"] == pytest.approx(.033, abs=.001)
    assert observed["total"] == pytest.approx(.312, abs=.001)
    assert data["B16"].value == "no peer with a disclosed figure"
    assert data["B17"].value == "no peer with a disclosed figure"


def test_recalculated_checks_have_no_failures_or_formula_errors(recalculated_workbook):
    wb = load_workbook(recalculated_workbook, data_only=True)
    checks = wb["Checks"]
    failed = [(checks.cell(r, 1).value, checks.cell(r, 5).value) for r in range(2, checks.max_row + 1) if checks.cell(r, 5).value != "PASS"]
    assert failed == []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert not (isinstance(cell.value, str) and cell.value.startswith("#")), (ws.title, cell.coordinate, cell.value)


def test_no_typed_peer_and_forecast_rate_values(recalculated_workbook):
    wb = load_workbook(recalculated_workbook, data_only=False)
    rec = wb["Reconciliation"]
    assert all(isinstance(rec.cell(r, 4).value, str) and rec.cell(r, 4).value.startswith("=") for r in range(3, 10))
    assumptions = wb["Assumptions"]
    for row in range(2, assumptions.max_row + 1):
        label = assumptions.cell(row, 1).value
        if label and any(term in str(label) for term in ("volume base", "volume low", "volume high", "price base", "price high")):
            assert isinstance(assumptions.cell(row, 2).value, str) and assumptions.cell(row, 2).value.startswith("=")


def test_delivered_model_has_stored_formula_results():
    delivered = ROOT / "model/cdd_model.xlsx"
    values = load_workbook(delivered, data_only=True)
    formulas = load_workbook(delivered, data_only=False)
    formula_cells = [(ws.title, cell.coordinate) for ws in formulas.worksheets for row in ws.iter_rows() for cell in row if cell.data_type == "f"]
    blanks = [(sheet, cell) for sheet, cell in formula_cells if values[sheet][cell].value is None]
    assert blanks == []


def test_p3_checks_and_secondary_peer_exclusion(recalculated_workbook):
    values = load_workbook(recalculated_workbook, data_only=True)
    checks = values["Checks"]
    failed = [(checks.cell(r, 1).value, checks.cell(r, 2).value, checks.cell(r, 3).value) for r in range(2, checks.max_row + 1) if checks.cell(r, 5).value != "PASS"]
    assert failed == []
    values_by_label = {checks.cell(r, 1).value: checks.cell(r, 2).value for r in range(2, checks.max_row + 1)}
    assert values_by_label["SG REG-008 exposure"] == pytest.approx(.4011488699, abs=1e-9)
    assert values_by_label["MY market growth a year"] == pytest.approx(.0594, abs=.0001)
    assert values_by_label["SG market growth a year"] == pytest.approx(.0491, abs=.0001)
    assert values_by_label["RightToWin Share momentum"] == "Weak"
    peers = values["Peers"]
    assert all("SECONDARY" not in str(peers.cell(r, 16).value) for r in range(2, peers.max_row + 1))


def test_p3b_tabs_have_number_formats(recalculated_workbook):
    wb = load_workbook(recalculated_workbook, data_only=False)
    for name in ("Peers", "Segments", "Target", "RightToWin"):
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, (int, float)):
                    assert cell.number_format != "General", (name, cell.coordinate)


def test_p5_right_to_win_corrections_and_table_formats(recalculated_workbook):
    formulas = load_workbook(recalculated_workbook, data_only=False)
    values = load_workbook(recalculated_workbook, data_only=True)
    right = values["RightToWin"]
    assert right["D5"].value == pytest.approx(.264, abs=.0001)
    assert right["E5"].value == pytest.approx(.369, abs=.0001)
    assert right["B5"].value == "Neutral"
    assert all(formulas["RightToWin"].cell(r,3).number_format == "0" for r in range(9,13))
    segments = formulas["Segments"]
    assert [segments.cell(1,c).value for c in range(6,10)] == ["Low gross margin", "Mid gross margin", "High gross margin", "Margin basis"]
    target = formulas["Target"]
    assert target["D53"].number_format == "0.00%"
    assert formulas["Segments"]["F2"].number_format == "0.0%"


def test_p5_promo_bridge_risk_values_and_formula_selected_cells(recalculated_workbook):
    formulas = load_workbook(recalculated_workbook, data_only=False)
    values = load_workbook(recalculated_workbook, data_only=True)
    src = formulas["Sources_Promo"]
    assert src["A1"].value == "SYNTHETIC – simulated target"
    assert src.max_row == 2105
    assert src["T3"].value.startswith("=VALUE(")
    assert src["U3"].value.startswith("=") and src["V3"].value.startswith("=")
    promo = values["Promo_Summary"]
    rows = range(9,39)
    donors = {(promo.cell(r,1).value, promo.cell(r,2).value) for r in rows if promo.cell(r,10).value == "Donor"}
    receivers = {(promo.cell(r,1).value, promo.cell(r,2).value) for r in rows if promo.cell(r,12).value == "Receiver"}
    assert donors == {("dairy",20), ("dairy",25), ("dairy",30), ("dairy",33), ("bakery_breakfast",30), ("bakery_breakfast",33), ("noodles_convenience",30), ("noodles_convenience",33)}
    assert receivers == {("snacks_confectionery",10), ("snacks_confectionery",15), ("snacks_confectionery",20), ("snacks_confectionery",25), ("sauces_condiments",10), ("sauces_condiments",15), ("sauces_condiments",20), ("noodles_convenience",10)}
    bridge = values["Value_Bridge"]
    results = {bridge.cell(r,1).value:r for r in range(1,bridge.max_row+1)}
    assert [bridge.cell(results["Lever 1 · spend reallocation"]+1,c).value for c in (2,3,4)] == pytest.approx([.257,.709,1.505],abs=.005)
    assert [bridge.cell(results["Price-pack gain"],c).value for c in (2,3,4)] == pytest.approx([.020,.082,.200],abs=.005)
    assert [bridge.cell(results["Net uplift"],c).value for c in (2,3,4)] == pytest.approx([-.123,.490,1.405],abs=.005)
    assert [bridge.cell(results["Value at entry multiple"],c).value for c in (2,3,4)] == pytest.approx([202.0,227.2,252.5],abs=.1)
    assert [bridge.cell(results["Value added"],c).value for c in (2,3,4)] == pytest.approx([-1.78,3.81,13.45],abs=.1)
    risks = values["Risks"]
    assert [risks.cell(r,5).value for r in (2,3,4)] == pytest.approx([-1.036,-2.780,-1.351],abs=.001)
    assert risks["B16"].value == pytest.approx(.312,abs=.001)
    assert risks["C16"].value == pytest.approx(.571,abs=.001)


def test_p5b_value_bridge_has_live_panel_inputs_and_no_typed_numbers(recalculated_workbook):
    formulas = load_workbook(recalculated_workbook, data_only=False)
    panel = formulas["Sources_Panel"]
    assert panel["A1"].value == "SYNTHETIC – simulated target"
    assert panel["A2"].value == "Country"
    assert panel.max_row > 2
    bridge = formulas["Value_Bridge"]
    assert bridge["A2"].value == "Panel input"
    assert next(r for r in range(1, bridge.max_row + 1) if bridge.cell(r, 1).value == "Addressable promotion spend") > 8
    assert all(not isinstance(cell.value, (int, float)) for row in bridge.iter_rows() for cell in row)
    bridge_rows = {bridge.cell(r, 1).value: r for r in range(1, bridge.max_row + 1)}
    assert bridge.cell(bridge_rows["Donor spend share of 2025 spend"], 2).number_format == "0.0%"
    assert bridge.cell(bridge_rows["Receiver ROI 2025"], 2).number_format == "0.0%"
    assert bridge.cell(bridge_rows["Donor ROI 2025"], 2).number_format == "0.0%"
    import re
    for sheet_name in ("Value_Bridge", "Risks"):
        for row in formulas[sheet_name].iter_rows():
            for cell in row:
                formula = cell.value
                if not (isinstance(formula, str) and formula.startswith("=")):
                    continue
                reduced = re.sub(r'"(?:[^"]|"")*"', "", formula)
                reduced = re.sub(r"\$?[A-Z]{1,3}\$?\d+", "CELL", reduced, flags=re.I)
                literals = [float(token) for token in re.findall(r"(?<![A-Z0-9_])(?:\d+\.\d+|\d+)(?![A-Z0-9_])", reduced, flags=re.I)]
                assert all(number in (0, 1, 2025) for number in literals), (sheet_name, cell.coordinate, formula, literals)
