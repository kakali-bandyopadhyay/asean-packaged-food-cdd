#!/usr/bin/env python3
"""Generate synthetic TargetCo financials and P&L (fixed seed)."""

from __future__ import annotations

import csv
import math
import random
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

SEED = 20261111
YEARS = [2021, 2022, 2023, 2024, 2025]
COUNTRIES = ["MY", "SG"]
CATEGORIES = [
    "dairy",
    "snacks_confectionery",
    "noodles_convenience",
    "sauces_condiments",
    "bakery_breakfast",
]
CHANNELS = {
    "MY": ["modern_trade", "convenience", "traditional_trade", "ecommerce"],
    "SG": ["modern_trade", "convenience", "ecommerce"],
}
CURRENCY = {"MY": "MYR", "SG": "SGD"}
RATE_LOCAL_PER_USD = {"MY": Decimal("4.5"), "SG": Decimal("1.35")}
OUT_DIR = Path("data") / "synthetic"
OUT_FIN = OUT_DIR / "target_financials.csv"
OUT_PNL = OUT_DIR / "target_pnl.csv"

# Sizing path in USD-equivalent millions. 2022 is price-led/higher; 2024 softer.
# The deliberately irregular path keeps every country-year total non-round.
TOTAL_USD = [169.873, 180.764, 186.834, 191.166, 197.846]
MY_SHARE = [0.6383, 0.6297, 0.6358, 0.6421, 0.6513]

# Country channel mix by year. 2025 is pinned to the requested bands.
# Stable category/channel affinities keep cell-level detail plausible; IPF then
# matches the separately controlled category and channel totals.
CATEGORY_CHANNEL_AFFINITY = {
    "MY": {
        "dairy": [0.42, 0.10, 0.40, 0.08],
        "snacks_confectionery": [0.48, 0.13, 0.29, 0.10],
        "noodles_convenience": [0.45, 0.14, 0.33, 0.08],
        "sauces_condiments": [0.44, 0.12, 0.36, 0.08],
        "bakery_breakfast": [0.50, 0.14, 0.28, 0.08],
    },
    "SG": {
        "dairy": [0.67, 0.23, 0.10],
        "snacks_confectionery": [0.66, 0.23, 0.11],
        "noodles_convenience": [0.63, 0.26, 0.11],
        "sauces_condiments": [0.64, 0.24, 0.12],
        "bakery_breakfast": [0.66, 0.24, 0.10],
    },
}

CHANNEL_SHARES = {
    "MY": {
        2021: {"modern_trade": 0.535, "convenience": 0.105, "traditional_trade": 0.330, "ecommerce": 0.030},
        2022: {"modern_trade": 0.515, "convenience": 0.110, "traditional_trade": 0.335, "ecommerce": 0.040},
        2023: {"modern_trade": 0.495, "convenience": 0.120, "traditional_trade": 0.330, "ecommerce": 0.055},
        2024: {"modern_trade": 0.475, "convenience": 0.125, "traditional_trade": 0.325, "ecommerce": 0.075},
        2025: {"modern_trade": 0.460, "convenience": 0.130, "traditional_trade": 0.330, "ecommerce": 0.080},
    },
    "SG": {
        2021: {"modern_trade": 0.710, "convenience": 0.245, "ecommerce": 0.045},
        2022: {"modern_trade": 0.700, "convenience": 0.245, "ecommerce": 0.055},
        2023: {"modern_trade": 0.685, "convenience": 0.247, "ecommerce": 0.068},
        2024: {"modern_trade": 0.670, "convenience": 0.243, "ecommerce": 0.087},
        2025: {"modern_trade": 0.650, "convenience": 0.240, "ecommerce": 0.110},
    },
}

# Category share anchors (2021) and trend in percentage points per year.
CAT_BASE = {
    "MY": {"dairy": 0.232, "snacks_confectionery": 0.183, "noodles_convenience": 0.180,
           "sauces_condiments": 0.200, "bakery_breakfast": 0.205},
    "SG": {"dairy": 0.210, "snacks_confectionery": 0.171, "noodles_convenience": 0.174,
           "sauces_condiments": 0.227, "bakery_breakfast": 0.218},
}
CAT_TREND = {
    "MY": {"dairy": -0.0025, "snacks_confectionery": 0.0018, "noodles_convenience": -0.0010,
           "sauces_condiments": 0.0012, "bakery_breakfast": 0.0005},
    "SG": {"dairy": -0.0020, "snacks_confectionery": 0.0010, "noodles_convenience": -0.0015,
           "sauces_condiments": 0.0020, "bakery_breakfast": 0.0005},
}

# Category gross margins by country and year (percent).
GM = {
    "MY": {
        2021: [26.4, 37.0, 31.8, 38.7, 29.5],
        2022: [25.9, 36.3, 31.2, 38.1, 28.9],
        2023: [26.0, 36.5, 31.4, 38.3, 29.1],
        2024: [26.2, 36.7, 31.6, 38.5, 29.3],
        2025: [26.4, 36.9, 31.8, 38.7, 29.5],
    },
    "SG": {
        2021: [26.8, 37.4, 32.2, 39.1, 29.9],
        2022: [26.3, 36.7, 31.6, 38.5, 29.3],
        2023: [26.5, 36.9, 31.8, 38.7, 29.5],
        2024: [26.7, 37.1, 32.0, 38.9, 29.7],
        2025: [26.8, 37.3, 32.2, 39.1, 29.9],
    },
}

# Trade spend as % of gross sales; MY is higher every year.
TRADE_RATE = {
    "MY": [0.158, 0.162, 0.155, 0.168, 0.165],
    "SG": [0.124, 0.128, 0.121, 0.133, 0.130],
}
AP_RATE = {
    "MY": [0.041, 0.043, 0.040, 0.045, 0.044],
    "SG": [0.052, 0.054, 0.050, 0.055, 0.053],
}
EBITDA_RATE = {
    "MY": [0.108, 0.089, 0.103, 0.118, 0.126],
    "SG": [0.098, 0.084, 0.099, 0.107, 0.115],
}


def d(x) -> Decimal:
    return Decimal(str(x))


def money_units(x_millions) -> int:
    """Decimal millions -> integer thousandths of a million."""
    return int((d(x_millions) * 1000).quantize(Decimal("1"), rounding=ROUND_HALF_UP))


def fmt_money(units: int) -> str:
    return f"{Decimal(units) / Decimal(1000):.3f}"


def pct(units: int, total_units: int) -> float:
    return 100.0 * units / total_units


def allocate_units(total_units: int, shares: list[float]) -> list[int]:
    """Largest-remainder allocation, preserving the integer total exactly."""
    raw = [total_units * s for s in shares]
    base = [int(math.floor(v + 1e-12)) for v in raw]
    remainder = total_units - sum(base)
    order = sorted(range(len(raw)), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:remainder]:
        base[i] += 1
    assert sum(base) == total_units
    return base


def ipf_matrix(row_totals: list[int], col_totals: list[int],
               base_weights: list[list[float]], rng: random.Random) -> list[list[float]]:
    """Positive matrix with exact row/column totals, used before controlled rounding."""
    weights = [
        [max(base_weights[i][j] * rng.lognormvariate(0.0, 0.08), 1e-9) for j in range(len(col_totals))]
        for i in range(len(row_totals))
    ]
    for _ in range(1000):
        for i, target in enumerate(row_totals):
            s = sum(weights[i])
            weights[i] = [v * target / s for v in weights[i]]
        for j, target in enumerate(col_totals):
            s = sum(weights[i][j] for i in range(len(row_totals)))
            for i in range(len(row_totals)):
                weights[i][j] *= target / s
    return weights


def controlled_round(weights: list[list[float]], row_totals: list[int],
                     col_totals: list[int]) -> list[list[int]]:
    """Round a float matrix while matching every row and column total exactly."""
    n_rows, n_cols = len(row_totals), len(col_totals)
    out = [[0] * n_cols for _ in range(n_rows)]
    for i in range(n_rows):
        floors = [int(math.floor(weights[i][j] + 1e-9)) for j in range(n_cols)]
        deficit = row_totals[i] - sum(floors)
        fracs = sorted(range(n_cols), key=lambda j: weights[i][j] - floors[j], reverse=True)
        for j in fracs[:deficit]:
            floors[j] += 1
        out[i] = floors

    # Repair column totals via same-row transfers; row totals are untouched.
    for _ in range(200000):
        col_sums = [sum(out[i][j] for i in range(n_rows)) for j in range(n_cols)]
        excess = [j for j in range(n_cols) if col_sums[j] > col_totals[j]]
        deficit = [j for j in range(n_cols) if col_sums[j] < col_totals[j]]
        if not excess and not deficit:
            break
        j = max(excess, key=lambda k: col_sums[k] - col_totals[k])
        k = min(deficit, key=lambda z: col_sums[z] - col_totals[z])
        candidates = [i for i in range(n_rows) if out[i][j] > 0]
        i = max(candidates, key=lambda r: out[r][j])
        out[i][j] -= 1
        out[i][k] += 1
    else:
        raise RuntimeError("column repair did not converge")

    assert all(sum(row) == row_totals[i] for i, row in enumerate(out))
    assert all(sum(out[i][j] for i in range(n_rows)) == col_totals[j] for j in range(n_cols))
    return out


def build_rows():
    rng = random.Random(SEED)
    rows = []

    for idx, year in enumerate(YEARS):
        # Country totals are built from the USD sizing path and MY revenue share.
        my_usd = d(TOTAL_USD[idx]) * d(MY_SHARE[idx])
        sg_usd = d(TOTAL_USD[idx]) - my_usd
        country_units = {
            "MY": money_units(my_usd * RATE_LOCAL_PER_USD["MY"]),
            "SG": money_units(sg_usd * RATE_LOCAL_PER_USD["SG"]),
        }

        for country in COUNTRIES:
            # Category shares: anchor + trend + independent seeded noise.
            shares = []
            for cat in CATEGORIES:
                value = (
                    CAT_BASE[country][cat]
                    + CAT_TREND[country][cat] * idx
                    + rng.gauss(0.0, 0.0025)
                )
                shares.append(max(value, 0.01))
            # Deliberate 2023 SG noodles soft patch: guarantees a category decline.
            if country == "SG" and year == 2023:
                shares[CATEGORIES.index("noodles_convenience")] -= 0.007
            share_sum = sum(shares)
            shares = [s / share_sum for s in shares]
            cat_units = allocate_units(country_units[country], shares)

            channels = CHANNELS[country]
            chan_shares = [CHANNEL_SHARES[country][year][ch] for ch in channels]
            chan_total = sum(chan_shares)
            chan_shares = [s / chan_total for s in chan_shares]
            chan_units = allocate_units(country_units[country], chan_shares)

            base_weights = [
                [cat_units[i] * CATEGORY_CHANNEL_AFFINITY[country][cat][j] for j in range(len(channels))]
                for i, cat in enumerate(CATEGORIES)
            ]
            matrix = controlled_round(
                ipf_matrix(cat_units, chan_units, base_weights, rng), cat_units, chan_units
            )
            for ci, cat in enumerate(CATEGORIES):
                for chi, channel in enumerate(channels):
                    rows.append({
                        "year": year,
                        "country": country,
                        "category": cat,
                        "channel": channel,
                        "net_revenue_local_m": matrix[ci][chi],
                        "currency": CURRENCY[country],
                        "gross_margin_pct": GM[country][year][ci],
                        "notes": "synthetic",
                    })
    return rows


def pnl_from_rows(rows):
    grouped = {}
    gm_weighted = {}
    for r in rows:
        key = (r["year"], r["country"])
        grouped[key] = grouped.get(key, 0) + r["net_revenue_local_m"]
        gm_weighted[key] = gm_weighted.get(key, Decimal(0)) + (
            d(r["net_revenue_local_m"]) * d(r["gross_margin_pct"])
        )

    pnl = []
    for idx, year in enumerate(YEARS):
        for country in COUNTRIES:
            key = (year, country)
            net = grouped[key]
            weighted_gm = gm_weighted[key] / d(net)
            gp = money_units(d(net) / 1000 * weighted_gm / 100)
            cogs = net - gp

            t = d(TRADE_RATE[country][idx])
            gross = money_units((d(net) / 1000) / (1 - t))
            trade = gross - net

            a_and_p = money_units((d(net) / 1000) * d(AP_RATE[country][idx]))
            ebitda = money_units((d(net) / 1000) * d(EBITDA_RATE[country][idx]))
            overheads = gp - a_and_p - ebitda
            assert overheads > 0

            pnl.append({
                "year": year,
                "country": country,
                "currency": CURRENCY[country],
                "gross_sales_local_m": gross,
                "trade_spend_local_m": trade,
                "net_revenue_local_m": net,
                "cogs_local_m": cogs,
                "gross_profit_local_m": gp,
                "a_and_p_local_m": a_and_p,
                "overheads_local_m": overheads,
                "ebitda_local_m": ebitda,
                "notes": "synthetic",
                "_weighted_gm": weighted_gm,
            })
    return pnl


def write_financials(rows):
    header = ["year", "country", "category", "channel", "net_revenue_local_m",
              "currency", "gross_margin_pct", "notes"]
    with OUT_FIN.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(header)
        for r in rows:
            w.writerow([
                r["year"], r["country"], r["category"], r["channel"],
                fmt_money(r["net_revenue_local_m"]), r["currency"],
                f"{r['gross_margin_pct']:.1f}", r["notes"],
            ])


def write_pnl(pnl):
    header = ["year", "country", "currency", "gross_sales_local_m", "trade_spend_local_m",
              "net_revenue_local_m", "cogs_local_m", "gross_profit_local_m",
              "a_and_p_local_m", "overheads_local_m", "ebitda_local_m", "notes"]
    with OUT_PNL.open("w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(header)
        for r in pnl:
            w.writerow([
                r["year"], r["country"], r["currency"],
                fmt_money(r["gross_sales_local_m"]), fmt_money(r["trade_spend_local_m"]),
                fmt_money(r["net_revenue_local_m"]), fmt_money(r["cogs_local_m"]),
                fmt_money(r["gross_profit_local_m"]), fmt_money(r["a_and_p_local_m"]),
                fmt_money(r["overheads_local_m"]), fmt_money(r["ebitda_local_m"]),
                r["notes"],
            ])


def verify(rows, pnl):
    checks = []

    def check(name, ok, detail=""):
        checks.append((name, bool(ok), detail))

    check("File 1 row count = 175", len(rows) == 175, f"{len(rows)} rows")
    check("File 2 row count = 10", len(pnl) == 10, f"{len(pnl)} rows")
    check("SG has no traditional_trade",
          all(r["channel"] != "traditional_trade" for r in rows if r["country"] == "SG"))
    check("All notes are synthetic",
          all(r["notes"] == "synthetic" for r in rows) and
          all(r["notes"] == "synthetic" for r in pnl))

    # P&L net revenue must reconcile exactly to File 1 (integer thousandths).
    by_key = {}
    for r in rows:
        by_key[(r["year"], r["country"])] = by_key.get((r["year"], r["country"]), 0) + r["net_revenue_local_m"]
    nrev_ok = all(p["net_revenue_local_m"] == by_key[(p["year"], p["country"])] for p in pnl)
    max_diff = max(abs(p["net_revenue_local_m"] - by_key[(p["year"], p["country"])]) for p in pnl)
    check("PnL net revenue = sum(File 1), exact to 0.001", nrev_ok, f"max diff {max_diff} thousandths")

    trade_ok = all(0.12 <= p["trade_spend_local_m"] / p["gross_sales_local_m"] <= 0.18 for p in pnl)
    min_trade = min(100 * p["trade_spend_local_m"] / p["gross_sales_local_m"] for p in pnl)
    max_trade = max(100 * p["trade_spend_local_m"] / p["gross_sales_local_m"] for p in pnl)
    check("Trade spend = 12-18% of gross sales", trade_ok, f"{min_trade:.3f}% to {max_trade:.3f}%")
    trade_my_higher = all(
        next(p for p in pnl if p["year"] == y and p["country"] == "MY")["trade_spend_local_m"] /
        next(p for p in pnl if p["year"] == y and p["country"] == "MY")["gross_sales_local_m"] >
        next(p for p in pnl if p["year"] == y and p["country"] == "SG")["trade_spend_local_m"] /
        next(p for p in pnl if p["year"] == y and p["country"] == "SG")["gross_sales_local_m"]
        for y in YEARS
    )
    check("MY trade-spend ratio higher than SG every year", trade_my_higher)

    gross_ok = all(p["gross_sales_local_m"] == p["net_revenue_local_m"] + p["trade_spend_local_m"] for p in pnl)
    check("Gross sales = net revenue + trade spend, exact to 0.001", gross_ok)

    gp_ok = all(p["gross_profit_local_m"] == p["net_revenue_local_m"] - p["cogs_local_m"] for p in pnl)
    check("Gross profit = net revenue - COGS, exact to 0.001", gp_ok)

    gm_diffs = []
    gm_rounded_ok = []
    for p in pnl:
        implied = Decimal(p["gross_profit_local_m"]) / Decimal(p["net_revenue_local_m"]) * 100
        weighted = p["_weighted_gm"]
        gm_diffs.append(abs(implied - weighted))
        gm_rounded_ok.append(f"{implied:.3f}" == f"{weighted:.3f}")
    check("Gross profit = revenue-weighted File 1 gross margin (3 dp)",
          all(gm_rounded_ok), f"max raw diff {max(gm_diffs):.6f} pp")

    ap_ok = all(0.03 <= p["a_and_p_local_m"] / p["net_revenue_local_m"] <= 0.06 for p in pnl)
    check("A&P = 3-6% of net revenue", ap_ok)

    ebitda_identity = all(
        p["ebitda_local_m"] == p["gross_profit_local_m"] - p["a_and_p_local_m"] - p["overheads_local_m"]
        for p in pnl
    )
    check("EBITDA = gross profit - A&P - overheads, exact to 0.001", ebitda_identity)

    usd_by_year = {y: 0.0 for y in YEARS}
    ebitda_usd = {y: 0.0 for y in YEARS}
    for p in pnl:
        rate = float(RATE_LOCAL_PER_USD[p["country"]])
        usd_by_year[p["year"]] += p["net_revenue_local_m"] / 1000 / rate
        ebitda_usd[p["year"]] += p["ebitda_local_m"] / 1000 / rate
    margins = {y: 100 * ebitda_usd[y] / usd_by_year[y] for y in YEARS}
    check("EBITDA margin 8-14% every year", all(8 <= m <= 14 for m in margins.values()),
          ", ".join(f"{y}:{m:.2f}%" for y, m in margins.items()))
    check("2022 company EBITDA margin is lowest", min(margins, key=margins.get) == 2022)

    # 2025 sizing and country mix.
    check("2025 USD-equivalent revenue is 150-250m", 150 <= usd_by_year[2025] <= 250,
          f"USD {usd_by_year[2025]:.3f}m")
    usd_2025_3 = Decimal(str(usd_by_year[2025])).quantize(Decimal("0.001"))
    check("2025 USD-equivalent is not a round figure",
          usd_2025_3 != usd_2025_3.to_integral_value(),
          f"USD {usd_2025_3:.3f}m")
    round_totals = [
        f"{p['year']}/{p['country']}={fmt_money(p['net_revenue_local_m'])}"
        for p in pnl if p["net_revenue_local_m"] % 100 == 0
    ]
    check("No country-year net revenue total is a round number",
          not round_totals,
          "all have non-zero 0.1m remainders" if not round_totals else ", ".join(round_totals))
    my_share = {}
    for y in YEARS:
        my = next(p for p in pnl if p["year"] == y and p["country"] == "MY")
        my_usd = my["net_revenue_local_m"] / 1000 / float(RATE_LOCAL_PER_USD["MY"])
        my_share[y] = 100 * my_usd / usd_by_year[y]
    check("MY revenue share 55-70% every year", all(55 <= x <= 70 for x in my_share.values()),
          ", ".join(f"{y}:{my_share[y]:.2f}%" for y in YEARS))

    growth = {y: 100 * (usd_by_year[y] / usd_by_year[y - 1] - 1) for y in YEARS[1:]}
    check("Company growth 2-7% every year and not constant",
          all(2 <= g <= 7 for g in growth.values()) and len({round(g, 3) for g in growth.values()}) == len(growth),
          ", ".join(f"{y}:{growth[y]:.2f}%" for y in growth))
    check("2022 growth is the strongest and 2024 the softest",
          max(growth, key=growth.get) == 2022 and min(growth, key=growth.get) == 2024)

    # Channel shares 2025.
    mix = {}
    for country in COUNTRIES:
        total = sum(r["net_revenue_local_m"] for r in rows if r["year"] == 2025 and r["country"] == country)
        mix[country] = {}
        for ch in CHANNELS[country]:
            val = sum(r["net_revenue_local_m"] for r in rows
                      if r["year"] == 2025 and r["country"] == country and r["channel"] == ch)
            mix[country][ch] = 100 * val / total
    check("MY 2025 channel mix in requested bands",
          40 <= mix["MY"]["modern_trade"] <= 50 and
          25 <= mix["MY"]["traditional_trade"] <= 35 and
          8 <= mix["MY"]["convenience"] <= 14 and
          5 <= mix["MY"]["ecommerce"] <= 9,
          ", ".join(f"{k}:{v:.2f}%" for k, v in mix["MY"].items()))
    check("SG 2025 channel mix in requested bands",
          60 <= mix["SG"]["modern_trade"] <= 70 and
          20 <= mix["SG"]["convenience"] <= 28 and
          7 <= mix["SG"]["ecommerce"] <= 12,
          ", ".join(f"{k}:{v:.2f}%" for k, v in mix["SG"].items()))

    ecom_usd = {}
    for y in YEARS:
        total = 0.0
        for p in pnl:
            if p["year"] != y:
                continue
            total += sum(r["net_revenue_local_m"] for r in rows
                         if r["year"] == y and r["country"] == p["country"] and r["channel"] == "ecommerce") / 1000 / float(RATE_LOCAL_PER_USD[p["country"]])
        ecom_usd[y] = 100 * total / usd_by_year[y]
    check("E-commerce share rises every year from 2021",
          all(ecom_usd[YEARS[i]] < ecom_usd[YEARS[i + 1]] for i in range(len(YEARS) - 1)) and
          2 <= ecom_usd[2021] <= 5,
          ", ".join(f"{y}:{ecom_usd[y]:.2f}%" for y in YEARS))

    # Gross margin constraints and ordering.
    gm_range = all(25 <= r["gross_margin_pct"] <= 40 for r in rows)
    check("Category gross margins 25-40%", gm_range)
    gm_move = all(
        abs(GM[c][y][i] - GM[c][y - 1][i]) <= 2.5
        for c in COUNTRIES for y in YEARS[1:] for i in range(len(CATEGORIES))
    )
    check("Category gross margins move <= 2.5 pp a year", gm_move)
    gm_order = all(
        GM[c][y][0] == min(GM[c][y]) and
        GM[c][y][1] > max(GM[c][y][0], GM[c][y][2], GM[c][y][4]) and
        GM[c][y][3] > max(GM[c][y][0], GM[c][y][2], GM[c][y][4])
        for c in COUNTRIES for y in YEARS
    )
    check("Dairy lowest; sauces/snacks highest, every year/country", gm_order)
    gm_2022_lower = all(GM[c][2022][i] < GM[c][2021][i] for c in COUNTRIES for i in range(len(CATEGORIES)))
    check("Gross margins slightly lower in 2022", gm_2022_lower)

    # A category decline in at least one year.
    cat_rev = {}
    for r in rows:
        key = (r["year"], r["country"], r["category"])
        cat_rev[key] = cat_rev.get(key, 0) + r["net_revenue_local_m"]
    declines = []
    for c in COUNTRIES:
        for cat in CATEGORIES:
            for y in YEARS[1:]:
                if cat_rev[(y, c, cat)] < cat_rev[(y - 1, c, cat)]:
                    declines.append((c, cat, y))
    check("At least one category declines in at least one year", len(declines) > 0,
          ", ".join(f"{c}/{cat}/{y}" for c, cat, y in declines[:4]))

    # Straight-line check: no category/channel has all four YoY growth rates equal.
    paths = []
    for c in COUNTRIES:
        for cat in CATEGORIES:
            paths.append((f"{c}/{cat}", [cat_rev[(y, c, cat)] for y in YEARS]))
        for ch in CHANNELS[c]:
            vals = [sum(r["net_revenue_local_m"] for r in rows
                        if r["year"] == y and r["country"] == c and r["channel"] == ch) for y in YEARS]
            paths.append((f"{c}/{ch}", vals))
    straight = []
    for name, vals in paths:
        rates = [vals[i] / vals[i - 1] for i in range(1, len(vals))]
        if max(rates) - min(rates) < 0.005:
            straight.append(name)
    check("No category/channel grows in a straight line (growth rates vary)", not straight,
          "all vary" if not straight else ", ".join(straight))

    return checks, {
        "usd_by_year": usd_by_year,
        "my_share": my_share,
        "growth": growth,
        "mix": mix,
        "ecom": ecom_usd,
        "ebitda": margins,
    }


def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = build_rows()
    pnl = pnl_from_rows(rows)
    write_financials(rows)
    write_pnl(pnl)
    checks, summary = verify(rows, pnl)

    print(f"Wrote {OUT_FIN} ({len(rows)} data rows + header)")
    print(f"Wrote {OUT_PNL} ({len(pnl)} data rows + header)")
    print(f"Seed: {SEED}")
    print("\nVALIDATION")
    print("-" * 78)
    for name, ok, detail in checks:
        print(f"[{'PASS' if ok else 'FAIL'}] {name}" + (f" | {detail}" if detail else ""))
    print("\nSUMMARY")
    print("-" * 78)
    print("USD-equivalent revenue by year (sizing only): " +
          ", ".join(f"{y}: {summary['usd_by_year'][y]:.2f}m" for y in YEARS))
    print("Company growth by year: " +
          ", ".join(f"{y}: {summary['growth'][y]:.2f}%" for y in summary['growth']))
    print("MY share by year: " +
          ", ".join(f"{y}: {summary['my_share'][y]:.2f}%" for y in YEARS))
    print("2025 channel shares:")
    for country in COUNTRIES:
        print(f"  {country}: " + ", ".join(f"{k} {v:.2f}%" for k, v in summary["mix"][country].items()))
    print("E-commerce share by year: " +
          ", ".join(f"{y}: {summary['ecom'][y]:.2f}%" for y in YEARS))
    print("Company EBITDA margin by year: " +
          ", ".join(f"{y}: {summary['ebitda'][y]:.2f}%" for y in YEARS))
    print("\nCOUNTRY P&L (local millions)")
    print("-" * 78)
    print(f"{'year':<5} {'co':<3} {'gross':>9} {'trade':>8} {'net':>9} {'cogs':>9} {'gp':>9} {'a&p':>7} {'ovh':>8} {'ebitda':>8} {'margin':>7}")
    for p in pnl:
        print(f"{p['year']:<5} {p['country']:<3} "
              f"{fmt_money(p['gross_sales_local_m']):>9} {fmt_money(p['trade_spend_local_m']):>8} "
              f"{fmt_money(p['net_revenue_local_m']):>9} {fmt_money(p['cogs_local_m']):>9} "
              f"{fmt_money(p['gross_profit_local_m']):>9} {fmt_money(p['a_and_p_local_m']):>7} "
              f"{fmt_money(p['overheads_local_m']):>8} {fmt_money(p['ebitda_local_m']):>8} "
              f"{100 * p['ebitda_local_m'] / p['net_revenue_local_m']:>6.2f}%")


if __name__ == "__main__":
    main()
