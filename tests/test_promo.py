import json
import csv
import hashlib
from pathlib import Path

import pytest

from analysis.promo_effectiveness import _make_panel_events, calculate_event_components


FIXTURE_PATH = Path(__file__).parent / "fixtures" / "promo_events.json"
PANEL_FIXTURE_PATH = Path(__file__).parent / "fixtures" / "promo_panel.json"
REPO_ROOT = FIXTURE_PATH.parents[2]
OUTPUT_DIR = REPO_ROOT / "outputs"


def test_three_event_hand_calculated_fixture_matches_six_decimals():
    fixture = json.loads(FIXTURE_PATH.read_text(encoding="utf-8"))
    assert len(fixture["events"]) == 3

    for event in fixture["events"]:
        spend_including_discount_once = sum(
            (event["base_price"] - net_price) * units
            for units, net_price in zip(event["promo_units"], event["promo_net_prices"])
        ) + event["display_fee_local"]
        assert spend_including_discount_once == pytest.approx(event["trade_spend_local"], abs=1e-9)
        result = calculate_event_components(
            base_price=event["base_price"],
            unit_cost=event["unit_cost"],
            baseline_units=event["baseline_units"],
            promo_units=event["promo_units"],
            trade_spend_local=event["trade_spend_local"],
            dip_gp=event["dip_gp"],
            cannibalised_gp=event["cannibalised_gp"],
        )
        assert result["roi"] == pytest.approx(event["expected_roi"], abs=0.0000005)


def test_panel_weekly_fixture_matches_e2_and_shares_overlapping_cannibalisation():
    fixture = json.loads(PANEL_FIXTURE_PATH.read_text(encoding="utf-8"))
    common = {"skus": fixture["skus"], "retailers": fixture["retailers"]}
    e2_events, _ = _make_panel_events(REPO_ROOT, {**common, **fixture["e2"]})
    e2 = next(event for event in e2_events if event["promo_event_id"] == "E2")
    assert e2["baseline_units"] == 200
    assert e2["incremental_gp"] == 440
    assert e2["dip_gp"] == 60
    assert e2["cannibalised_gp"] == 21
    assert e2["trade_spend_local"] == 680
    assert e2["roi"] == pytest.approx(-0.472059, abs=0.0000005)

    overlap_events, _ = _make_panel_events(REPO_ROOT, {**common, **fixture["overlap"]})
    by_id = {event["promo_event_id"]: event for event in overlap_events}
    assert by_id["E2"]["cannibalised_gp"] == pytest.approx(17)
    assert by_id["E4"]["cannibalised_gp"] == pytest.approx(4)
    assert by_id["E2"]["cannibalised_gp"] + by_id["E4"]["cannibalised_gp"] == pytest.approx(21)


def test_finished_output_has_2103_events_preserved_rois_and_exact_depth_table():
    events = list(csv.DictReader((OUTPUT_DIR / "promo_events.csv").open(encoding="utf-8-sig", newline="")))
    assert len(events) == 2103
    digest_input = "\n".join(
        f"{event['promo_event_id']},{float(event['roi']):.9f}"
        for event in sorted(events, key=lambda event: event["promo_event_id"])
    )
    assert hashlib.sha256(digest_input.encode()).hexdigest() == "b4b62340d1680275d1921ac3abccd983cec516f22ac3006bc681e8314c47b93e"
    assigned_dip_weeks = [
        (event["sku_id"], event["retailer_id"], day)
        for event in _make_panel_events(REPO_ROOT)[0]
        for day in event.get("dip_weeks", [])
    ]
    assert len(assigned_dip_weeks) == len(set(assigned_dip_weeks))
    for event in events:
        recombined = (float(event["incremental_gp"]) - float(event["dip_gp"]) - float(event["cannibalised_gp"]) - float(event["trade_spend_local"])) / float(event["trade_spend_local"])
        assert float(event["roi"]) == pytest.approx(recombined, abs=1e-12)

def test_finished_summary_reconciles_and_only_country_rows_have_local_totals():
    events = list(csv.DictReader((OUTPUT_DIR / "promo_events.csv").open(encoding="utf-8-sig", newline="")))
    summary = list(csv.DictReader((OUTPUT_DIR / "promo_summary.csv").open(encoding="utf-8-sig", newline="")))
    country_rows = [row for row in summary if row["dimension"] == "country"]
    assert {row["value"] for row in country_rows} == {"MY", "SG"}
    for metric in ("incremental_gp", "dip_gp", "cannibalised_gp", "trade_spend_local"):
        assert sum(float(row[metric]) for row in country_rows) == pytest.approx(sum(float(event[metric]) for event in events), abs=0.01)
        usd_metric = f"{metric}_usd"
        assert sum(float(row[usd_metric]) for row in country_rows) == pytest.approx(
            sum(float(row[usd_metric]) for row in summary if row["dimension"] == "category"), abs=0.01
        )
    assert sum(int(row["events"]) for row in country_rows) == len(events)
    assert {row["value"] for row in summary if row["dimension"] == "country_category"} >= {"MY|dairy", "SG|dairy"}
    for row in summary:
        if row["dimension"] != "country":
            assert all(row[metric] == "" for metric in ("incremental_gp", "dip_gp", "cannibalised_gp", "trade_spend_local"))

    depth_rows = {row["value"]: row for row in summary if row["dimension"] == "depth"}
    expected = {
        "10%": (1053, 0.452, 0.067),
        "15%": (558, 0.534, -0.040),
        "20%": (154, 0.708, -0.142),
        "25%": (54, 0.870, -0.228),
        "30%": (144, 0.965, -0.357),
        "33%": (140, 1.000, -0.412),
    }
    assert set(depth_rows) == set(expected)
    for depth, (count, loss_share, median_roi) in expected.items():
        row = depth_rows[depth]
        assert int(row["events"]) == count
        assert float(row["loss_making_share"]) == pytest.approx(loss_share, abs=0.0005)
        assert float(row["median_roi"]) == pytest.approx(median_roi, abs=0.0005)

