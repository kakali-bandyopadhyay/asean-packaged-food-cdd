"""Promotion economics for the synthetic TargetCo weekly panel."""

from __future__ import annotations

import argparse
import csv
import math
import statistics
from collections import defaultdict
from datetime import date, timedelta
from pathlib import Path
from typing import Iterable


REPO_ROOT = Path(__file__).resolve().parents[1]


def calculate_event_components(
    *,
    base_price: float,
    unit_cost: float,
    baseline_units: float,
    promo_units: Iterable[float],
    trade_spend_local: float,
    dip_gp: float = 0.0,
    cannibalised_gp: float = 0.0,
) -> dict[str, float]:
    """Return ROI components using the regular-price unit margin.

    ``trade_spend_local`` is already inclusive of the promotion discount.
    """
    margin = float(base_price) - float(unit_cost)
    incremental_gp = sum(float(units) - float(baseline_units) for units in promo_units) * margin
    dip_gp = float(dip_gp)
    cannibalised_gp = float(cannibalised_gp)
    spend = float(trade_spend_local)
    roi = (incremental_gp - dip_gp - cannibalised_gp - spend) / spend if spend else math.nan
    roi_without_dip_cannibalisation = (incremental_gp - spend) / spend if spend else math.nan
    return {
        "unit_margin": margin,
        "incremental_gp": incremental_gp,
        "dip_gp": dip_gp,
        "cannibalised_gp": cannibalised_gp,
        "trade_spend_local": spend,
        "roi": roi,
        "roi_without_dip_cannibalisation": roi_without_dip_cannibalisation,
    }


def _number(value: str | int | float | None, *, default: float = 0.0) -> float:
    if value is None or str(value).strip() == "":
        return default
    return float(value)


def _read_csv(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def _write_csv(path: Path, rows: list[dict], fieldnames: list[str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def _classify(roi: float) -> str:
    if roi >= 0:
        return "keep"
    if roi >= -0.5:
        return "fix"
    return "stop"


def _quarter(day: date) -> tuple[int, int]:
    return day.year, (day.month - 1) // 3 + 1


def _baseline_for_pair(
    pair_rows: list[dict],
    event_day: date,
) -> tuple[float, bool]:
    quarter = _quarter(event_day)
    quarter_values = [r["units"] for r in pair_rows if _quarter(r["day"]) == quarter and r["baseline_valid"]]
    if quarter_values:
        return sum(quarter_values) / len(quarter_values), False
    all_values = [r["units"] for r in pair_rows if r["baseline_valid"]]
    if not all_values:
        raise ValueError(f"No valid baseline weeks for SKU/retailer at {event_day}")
    return sum(all_values) / len(all_values), True


def _make_panel_events(repo_root: Path, panel_fixture: dict | None = None) -> tuple[list[dict], list[dict]]:
    if panel_fixture is None:
        weekly = _read_csv(repo_root / "data" / "synthetic" / "promo_weekly.csv")
        skus = {r["sku_id"]: r for r in _read_csv(repo_root / "data" / "synthetic" / "sku_master.csv")}
        retailers = {r["retailer_id"]: r for r in _read_csv(repo_root / "data" / "synthetic" / "retailer_master.csv")}
    else:
        weekly = [dict(row) for row in panel_fixture["weekly"]]
        skus = {r["sku_id"]: dict(r) for r in panel_fixture["skus"]}
        retailers = {r["retailer_id"]: dict(r) for r in panel_fixture["retailers"]}

    pair_rows: dict[tuple[str, str], list[dict]] = defaultdict(list)
    event_rows: dict[str, list[dict]] = defaultdict(list)
    for raw in weekly:
        row = dict(raw)
        row["day"] = date.fromisoformat(row["week_start"])
        row["units"] = _number(row["units"])
        row["base_price"] = _number(row["base_price"])
        row["net_price"] = _number(row["net_price"])
        row["trade_spend_local"] = _number(row["trade_spend_local"])
        row["promo"] = str(row["promo_flag"]).strip() == "1"
        pair_rows[(row["sku_id"], row["retailer_id"])].append(row)
        if row["promo"] and row["promo_event_id"].strip():
            event_rows[row["promo_event_id"].strip()].append(row)

    # Exclude promotional weeks and the two following weeks from baseline samples.
    for pair, rows in pair_rows.items():
        rows.sort(key=lambda r: r["day"])
        promo_days = sorted(r["day"] for r in rows if r["promo"])
        for row in rows:
            row["baseline_valid"] = not row["promo"] and not any(
                timedelta(days=0) < row["day"] - pd < timedelta(days=15) for pd in promo_days
            )

    # Events are expected to identify one SKU/retailer promotion.
    events = []
    for event_id, rows in event_rows.items():
        rows.sort(key=lambda r: r["day"])
        sku_id, retailer_id = rows[0]["sku_id"], rows[0]["retailer_id"]
        if any(r["sku_id"] != sku_id or r["retailer_id"] != retailer_id for r in rows):
            raise ValueError(f"Event {event_id} spans multiple SKU/retailer pairs")
        sku, retailer = skus[sku_id], retailers[retailer_id]
        unit_cost = _number(sku["unit_cost"])
        baseline, fallback = _baseline_for_pair(pair_rows[(sku_id, retailer_id)], rows[0]["day"])
        events.append({
            "promo_event_id": event_id,
            "rows": rows,
            "sku_id": sku_id,
            "retailer_id": retailer_id,
            "country": rows[0]["country"],
            "category": sku["category"],
            "retailer_type": retailer["channel"],
            "promo_depth_pct": max(_number(r["promo_depth_pct"]) for r in rows),
            "baseline_units": baseline,
            "fallback_baseline": fallback,
            "unit_cost": unit_cost,
            "unit_margin": rows[0]["base_price"] - unit_cost,
            "incremental_gp": sum((r["units"] - baseline) * (r["base_price"] - unit_cost) for r in rows),
            "trade_spend_local": sum(r["trade_spend_local"] for r in rows),
        })

    # Assign each post-event week to its preceding event, stopping at the next event.
    events_by_pair: dict[tuple[str, str], list[dict]] = defaultdict(list)
    for event in events:
        events_by_pair[(event["sku_id"], event["retailer_id"])].append(event)
    dip_owner: dict[tuple[str, str, date], dict] = {}
    for pair, pair_events in events_by_pair.items():
        pair_events.sort(key=lambda e: e["rows"][0]["day"])
        rows = pair_rows[pair]
        for idx, event in enumerate(pair_events):
            end_of_event = event["rows"][-1]["day"]
            next_start = pair_events[idx + 1]["rows"][0]["day"] if idx + 1 < len(pair_events) else None
            candidates = [r for r in rows if r["day"] > end_of_event and r["day"] <= end_of_event + timedelta(days=14)]
            for r in candidates:
                if next_start is not None and r["day"] >= next_start:
                    break
                key = (pair[0], pair[1], r["day"])
                if key not in dip_owner:
                    dip_owner[key] = event
                    event.setdefault("dip_weeks", []).append(r["day"].isoformat())
                    event["dip_gp"] = event.get("dip_gp", 0.0) + max(event["baseline_units"] - r["units"], 0.0) * (r["base_price"] - event["unit_cost"])

    active_by_group_week: dict[tuple[str, str, date], list[dict]] = defaultdict(list)
    for event in events:
        for r in event["rows"]:
            active_by_group_week[(event["retailer_id"], event["category"], r["day"])].append(event)

    # Each non-promoted SKU's lost gross profit is apportioned across overlapping events.
    for group_week, active in active_by_group_week.items():
        retailer_id, category, day = group_week
        promoted_ids = {e["sku_id"] for e in active}
        weights = [sum(r["units"] for r in e["rows"] if r["day"] == day) for e in active]
        weight_total = sum(weights)
        if weight_total <= 0:
            continue
        for (sku_id, pair_retailer), rows in pair_rows.items():
            if pair_retailer != retailer_id or sku_id in promoted_ids or skus[sku_id]["category"] != category:
                continue
            row = next((r for r in rows if r["day"] == day), None)
            if row is None or row["promo"] or (sku_id, retailer_id, day) in dip_owner:
                continue
            baseline, _ = _baseline_for_pair(rows, day)
            lost_gp = max(baseline - row["units"], 0.0) * (row["base_price"] - _number(skus[sku_id]["unit_cost"]))
            for event, weight in zip(active, weights):
                event["cannibalised_gp"] = event.get("cannibalised_gp", 0.0) + lost_gp * weight / weight_total

    for event in events:
        components = calculate_event_components(
            base_price=event["unit_margin"] + event["unit_cost"],
            unit_cost=event["unit_cost"],
            baseline_units=event["baseline_units"],
            promo_units=[r["units"] for r in event["rows"]],
            trade_spend_local=event["trade_spend_local"],
            dip_gp=0,
            cannibalised_gp=0,
        )
        spend = event["trade_spend_local"]
        dip_gp = event.get("dip_gp", 0.0)
        cannibalised_gp = event.get("cannibalised_gp", 0.0)
        event.update(components)
        event["incremental_gp"] = sum((r["units"] - event["baseline_units"]) * (r["base_price"] - event["unit_cost"]) for r in event["rows"])
        event["dip_gp"] = dip_gp
        event["cannibalised_gp"] = cannibalised_gp
        event["roi"] = (event["incremental_gp"] - dip_gp - cannibalised_gp - spend) / spend if spend else math.nan
        event["roi_without_dip_cannibalisation"] = (event["incremental_gp"] - spend) / spend if spend else math.nan
        event["class"] = _classify(event["roi"])
        event["promo_start"] = event["rows"][0]["day"].isoformat()
        event["promo_weeks"] = len(event["rows"])
    return events, weekly


def _fx_rates(repo_root: Path) -> dict[tuple[str, int], float]:
    rates = {}
    for row in _read_csv(repo_root / "data" / "public" / "macro_food_fx.csv"):
        if "_pa.nus.fcrf_" in row["id"] and row["country"] in {"MY", "SG"}:
            rates[(row["country"], int(row["year"]))] = _number(row["value"])
    return rates


def _summary_rows(events: list[dict], fx_rates: dict[tuple[str, int], float]) -> list[dict]:
    """Summarize local amounts only within countries and convert mixed groups to USD."""
    dimensions: list[tuple[str, str, list[dict]]] = []
    for country in sorted({e["country"] for e in events}):
        country_events = [e for e in events if e["country"] == country]
        dimensions.append(("country", country, country_events))
        for category in sorted({e["category"] for e in country_events}):
            dimensions.append(("country_category", f"{country}|{category}", [e for e in country_events if e["category"] == category]))
    for dimension in ("category", "retailer_type", "depth", "class"):
        grouped: dict[str, list[dict]] = defaultdict(list)
        for event in events:
            value = f"{event['promo_depth_pct']:g}%" if dimension == "depth" else str(event[dimension])
            grouped[value].append(event)
        dimensions.extend((dimension, value, group) for value, group in sorted(grouped.items()))

    amount_fields = ("incremental_gp", "dip_gp", "cannibalised_gp", "trade_spend_local")
    rows = []
    for dimension, value, group in dimensions:
        country_only = dimension == "country"
        usd = {field: 0.0 for field in amount_fields}
        for event in group:
            year = int(event["promo_start"][:4])
            rate = fx_rates.get((event["country"], year))
            if rate is None or rate <= 0:
                raise ValueError(f"Missing positive USD exchange rate for {event['country']} {year}")
            for field in amount_fields:
                usd[field] += event[field] / rate
        rois = [e["roi"] for e in group if math.isfinite(e["roi"])]
        row = {
            "dimension": dimension,
            "value": value,
            "events": len(group),
            "loss_making_share": sum(e["roi"] < 0 for e in group) / len(group),
            "median_roi": statistics.median(rois) if rois else math.nan,
        }
        for field in amount_fields:
            row[field] = sum(e[field] for e in group) if country_only else ""
            row[f"{field}_usd"] = usd[field]
        row.update({"keep": sum(e["class"] == "keep" for e in group),
                    "fix": sum(e["class"] == "fix" for e in group),
                    "stop": sum(e["class"] == "stop" for e in group)})
        rows.append(row)
    return rows


def _write_quartile_chart(events: list[dict], path: Path) -> None:
    finite_events = sorted((e for e in events if math.isfinite(e["roi"])), key=lambda e: e["roi"])
    if not finite_events:
        raise ValueError("No finite ROI values for quartile chart")
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.ticker import PercentFormatter

    depths = sorted({e["promo_depth_pct"] for e in events})
    loss_share = [sum(e["roi"] < 0 for e in events if e["promo_depth_pct"] == d) /
                  sum(e["promo_depth_pct"] == d for e in events) for d in depths]
    quartile_events = [[], [], [], []]
    for index, event in enumerate(finite_events):
        quartile_events[min(index * 4 // len(finite_events), 3)].append(event["roi"])
    quartile_medians = [statistics.median(group) for group in quartile_events]
    fig, axes = plt.subplots(1, 2, figsize=(11, 4.5), constrained_layout=True)
    axes[0].plot(depths, loss_share, marker="o", color="#1565c0", linewidth=2)
    axes[0].set(title="Loss-making share by promotion depth", xlabel="Promotion depth", ylabel="Loss-making promotions")
    axes[0].set_xticks(depths, [f"{depth:g}%" for depth in depths])
    # Leave clear space above the 100% labels and below the baseline labels.
    axes[0].set_ylim(-0.08, 1.14)
    axes[0].yaxis.set_major_formatter(PercentFormatter(1))
    for x, y in zip(depths, loss_share):
        axes[0].annotate(f"{y:.0%}", (x, y), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8)
    axes[0].grid(axis="y", alpha=.25)
    bar_colors = ["#c62828" if value < 0 else "#2e7d32" for value in quartile_medians]
    bars = axes[1].bar(["Q1", "Q2", "Q3", "Q4"], quartile_medians, color=bar_colors)
    axes[1].axhline(0, color="#455a64", linewidth=1)
    axes[1].set(title="Median ROI by ROI quartile", xlabel="ROI quartile", ylabel="Median ROI")
    axes[1].yaxis.set_major_formatter(PercentFormatter(1))
    for bar, value in zip(bars, quartile_medians):
        axes[1].annotate(f"{value:.0%}", (bar.get_x() + bar.get_width()/2, value),
                         xytext=(0, 4 if value >= 0 else -12), textcoords="offset points",
                         ha="center", va="bottom" if value >= 0 else "top", fontsize=8)
    low, high = min(quartile_medians), max(quartile_medians)
    span = max(high - low, 0.2)
    axes[1].set_ylim(min(low, 0) - span * 0.22, max(high, 0) + span * 0.26)
    axes[1].grid(axis="y", alpha=.25)
    fig.suptitle(f"Synthetic data · Promotion results (n={len(finite_events)})")
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, format="svg")
    plt.close(fig)


def build_outputs(repo_root: Path = REPO_ROOT) -> list[dict]:
    events, _ = _make_panel_events(repo_root)
    output_dir = repo_root / "outputs"
    event_columns = [
        "promo_event_id", "country", "category", "retailer_id", "retailer_type", "sku_id", "promo_start", "promo_weeks",
        "promo_depth_pct", "baseline_units", "fallback_baseline", "unit_margin", "incremental_gp", "dip_gp",
        "cannibalised_gp", "trade_spend_local", "roi_without_dip_cannibalisation", "roi", "class",
    ]
    _write_csv(output_dir / "promo_events.csv", events, event_columns)
    summary = _summary_rows(events, _fx_rates(repo_root))
    _write_csv(output_dir / "promo_summary.csv", summary, list(summary[0]))
    _write_quartile_chart(events, output_dir / "promo_roi_quartiles.svg")
    return events


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo-root", type=Path, default=REPO_ROOT)
    args = parser.parse_args()
    events = build_outputs(args.repo_root.resolve())
    print(f"Wrote {len(events)} promotion events to outputs/promo_events.csv and outputs/promo_summary.csv")


if __name__ == "__main__":
    main()
