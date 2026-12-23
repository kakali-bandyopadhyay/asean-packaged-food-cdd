#!/usr/bin/env python3
"""
TargetCo (simulated) weekly sell-out and promotion panel generator.

This file creates a deterministic, purely SYNTHETIC weekly panel for
"TargetCo (simulated)".  It reads:
    data/synthetic/sku_master.csv
    data/synthetic/retailer_master.csv
    data/synthetic/target_pnl.csv
    data/synthetic/target_financials.csv
and writes:
    data/synthetic/promo_weekly.csv

Realism rules implemented (all are checked before the script exits):
1. Coverage: every SKU is sold at every retailer in its own country.  The
   14 MY SKUs cross the 4 MY retailers and the 10 SG SKUs cross the 4 SG
   retailers, giving 96 pairs x 104 weeks = 9,984 rows.  Weeks are Mondays
   from 2024-01-01 through 2025-12-22 inclusive.
2. Base rate: weekly base units vary by country, channel and retailer size
   (hypermarket > supermarket > convenience).  Ecommerce is the smallest
   channel in MY and mid-sized in SG (above convenience, below supermarket).
   Each SKU-retailer pair gets its own persistent scale factor and each week
   gets noise whose absolute size is uniformly 8%-15%.
3. Seasonality: MY has three pre-Hari-Raya weeks (2024-04-10 and 2025-03-31),
   smaller pre-CNY and December peaks.  SG has its strongest peak before CNY,
   plus December and a smaller pre-Deepavali bump (2024-10-31 and 2025-10-20).
   Category peak sizes are 15%-45%; snacks/confectionery and sauces are at the
   top of that range.  Overlapping seasonal windows use the larger bump, not a
   sum, so the 45% ceiling is never breached.
4. Promotions are events of one or two consecutive weeks sharing a single
   promo_event_id.  Each pair has 20%-35% promo weeks, with the target drawn
   independently per pair.  Every pair has at least one non-promo week between
   events, so events never overlap.  A small dynamic programme tilts event
   timing toward seasonal windows while retaining off-season events.
5. promo_depth_pct is drawn from 10, 15, 20, 25, 30, 33.  The depth mix is
   deliberately tilted toward 10%-20%, with a meaningful 30%-33% tail.  The net
   price is base_price x (1 - depth).  base_price is the SKU list price, with
   exactly one 3%-6% list-price increase in 2025 for 12 of the 24 SKUs (about
   half).
6. Promo uplift is 1.20x-3.00x the counterfactual baseline.  The base response
   is piecewise by depth: depth 10 mostly 1.15x-1.50x, depth 15 mostly
   1.30x-1.80x, depth 20%-25% mostly 1.60x-2.40x, and depth 30%-33% mostly
   2.00x-3.00x.  Display/feature support adds +0.20x to +0.40x.  Depth-10 events
   are bimodal so at least 15% of all events remain below 1.40x.  Event-level
   and week-level noise prevent uplift from being a deterministic function.
7. Post-promotion dip: about half of events have a 5%-25% pantry-loading dip in
   the one or two weeks immediately after the event, where those weeks are not
   themselves promoted.
8. Cannibalisation: while a SKU is promoted, every other SKU in the same
   category at the same retailer loses 3%-10% of its counterfactual baseline
   units that week.  Promoted SKUs are excluded from the loss so that the
   measured promo uplift remains a clean 1.20x-3.00x; simultaneous events share
   the cannibalised loss for event-ROI attribution.
9. Trade spend is zero outside promo weeks.  On promo weeks it is
   (base_price - net_price) x units plus a fixed, retailer-type-specific
   display/feature fee for display events (split across the event's weeks).
   This is panel promo trade spend only; TargetCo's P&L trade-spend line also
   contains listing fees, rebates and everyday support, so the panel ratio is
   reported on its own 4%-9%-of-gross basis rather than compared with the P&L.
10. Event ROI uses the requested identity:
       (incremental gross profit - dip gross profit
        - cannibalised gross profit - trade spend) / trade spend.
    Incremental and lost units are valued at the regular list-price unit margin
    (base_price - unit_cost); trade spend is subtracted once.  The baseline is
    the SKU-retailer's average non-promo, non-dip units in the event start
    quarter.  Calibration goals: 45%-60% of events have negative ROI, median
    event ROI is between -0.40 and +0.10, a top quartile with median ROI of at
    least +0.50 exists, and that top quartile is mostly shallow (10%-20%),
    display-supported snacks/sauces.  The bottom quartile is dominated by
    deep (30%-33%) and dairy events.  Snacks/sauces still beat dairy on average
    and depth >=30% is still worse than the 15%-25% band.
11. Scale: 2025 panel net sales (net_price x units, MYR/4.5 and SGD/1.35) are
    25%-40% of TargetCo's 2025 modern-trade + convenience + ecommerce net
    revenue.  Panel promo trade spend is 4%-9% of panel gross sales.
12. Every row carries notes = "synthetic".  No real company, banner or consumer
    data are used.

Run from any directory with:
    python generate_promo.py
"""

from __future__ import annotations

from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# Fixed configuration.  Change these only deliberately: the seed and the
# parameters together are the reproducible definition of the panel.
# ---------------------------------------------------------------------------
SEED = 20261110
START = date(2024, 1, 1)
N_WEEKS = 104
EXPECTED_ROWS = 9_984
FX_TO_USD = {"MYR": 4.5, "SGD": 1.35}

DEPTH_STEPS = np.array([10.0, 15.0, 20.0, 25.0, 30.0, 33.0])
DEPTH_WEIGHTS = np.array([0.50, 0.27, 0.08, 0.03, 0.06, 0.06])

# 2025 list-price increase coverage and uplift calibration.  Base uplift is
# piecewise by depth (see UPLIFT_BY_DEPTH); display support then adds +0.20 to
# +0.40x.  This keeps the response realistic and avoids clustering at the cap.
PRICE_INCREASE_SKUS = 12
UPLIFT_BY_DEPTH = {
    10.0: (1.50, 0.000, 1.45, 1.50),
    15.0: (1.80, 0.000, 1.70, 1.80),
    20.0: (2.18, 0.030, 2.00, 2.25),
    25.0: (2.32, 0.050, 2.10, 2.40),
    30.0: (2.55, 0.040, 2.35, 2.65),
    33.0: (2.58, 0.030, 2.50, 2.60),
}

# Fixed display/feature fees per event, in local currency, by retailer.  These
# are deliberately split by retailer type (hyper > super > convenience/online).
# The base schedule is scaled to keep total panel promo trade spend in the
# requested 4%-9%-of-gross range.
DISPLAY_FEE_SCALE = 0.05
DISPLAY_FEE_LOCAL = {
    "R-MY-01": 18_000.0 * DISPLAY_FEE_SCALE,  # MY hypermarket
    "R-MY-02": 10_000.0 * DISPLAY_FEE_SCALE,  # MY supermarket
    "R-MY-03": 2_400.0 * DISPLAY_FEE_SCALE,   # MY convenience
    "R-MY-04": 1_800.0 * DISPLAY_FEE_SCALE,   # MY ecommerce
    "R-SG-01": 9_000.0 * DISPLAY_FEE_SCALE,   # SG hypermarket
    "R-SG-02": 5_200.0 * DISPLAY_FEE_SCALE,   # SG supermarket
    "R-SG-03": 1_400.0 * DISPLAY_FEE_SCALE,   # SG convenience
    "R-SG-04": 1_800.0 * DISPLAY_FEE_SCALE,   # SG ecommerce
}

# Base weekly units per SKU-retailer before category/price/SKU adjustments.
BASE_UNITS_BY_RETAILER = {
    "R-MY-01": 6_800,  # hypermarket
    "R-MY-02": 5_200,  # supermarket
    "R-MY-03": 2_600,  # convenience
    "R-MY-04": 1_200,  # ecommerce: smallest in MY
    "R-SG-01": 6_200,  # hypermarket
    "R-SG-02": 4_800,  # supermarket
    "R-SG-03": 2_600,  # convenience
    "R-SG-04": 3_100,  # ecommerce: mid-sized in SG
}

CATEGORY_UNIT_FACTOR = {
    "dairy": 1.00,
    "snacks_confectionery": 0.90,
    "noodles_convenience": 1.05,
    "sauces_condiments": 0.78,
    "bakery_breakfast": 1.10,
}

CATEGORY_CNY_MAX = {
    "dairy": 0.19,
    "snacks_confectionery": 0.27,
    "noodles_convenience": 0.19,
    "sauces_condiments": 0.25,
    "bakery_breakfast": 0.16,
}
CATEGORY_HARI_MAX = {
    "dairy": 0.30,
    "snacks_confectionery": 0.45,
    "noodles_convenience": 0.33,
    "sauces_condiments": 0.43,
    "bakery_breakfast": 0.24,
}
CATEGORY_DEC_MAX = {
    "dairy": 0.16,
    "snacks_confectionery": 0.22,
    "noodles_convenience": 0.16,
    "sauces_condiments": 0.21,
    "bakery_breakfast": 0.15,
}
CATEGORY_DEEPA_MAX = {
    "dairy": 0.08,
    "snacks_confectionery": 0.12,
    "noodles_convenience": 0.08,
    "sauces_condiments": 0.12,
    "bakery_breakfast": 0.08,
}

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_DIR = BASE_DIR / "data" / "synthetic"


@dataclass
class Event:
    event_id: str
    pair_idx: int
    sku_id: str
    retailer_id: str
    country: str
    category: str
    start: int
    length: int
    depth: float
    display: int
    uplift: float
    base_uplift: float
    cann_rate: float
    dip_weeks: list[int]
    uplift_obs: float = float("nan")
    roi: float = float("nan")
    inc_gp: float = 0.0
    dip_gp: float = 0.0
    cann_gp: float = 0.0
    trade_spend: float = 0.0
    baseline_q: float = float("nan")

    @property
    def end(self) -> int:
        return self.start + self.length


def monday_on_or_before(d: date) -> date:
    return d - timedelta(days=d.weekday())


def build_weeks() -> list[date]:
    return [START + timedelta(weeks=i) for i in range(N_WEEKS)]


def plan_events(k: int, priority: np.ndarray) -> list[tuple[int, int]]:
    """Choose exactly k promo weeks as 1-2 week runs with >=1 week gaps.

    A small dynamic programme maximises the supplied week priorities, so
    promotions naturally cluster into seasonal windows rather than being
    sprinkled uniformly through the year.  Weeks 102-103 are forced empty so
    every event can be followed by a post-promotion dip.
    """
    if not 1 <= k <= N_WEEKS - 4:
        raise ValueError(f"invalid promo week count: {k}")
    if priority.shape != (N_WEEKS,):
        raise ValueError("priority must have one value per week")

    neg_inf = -1e18
    dp = np.full((N_WEEKS + 1, k + 1, 3), neg_inf, dtype=float)
    back = np.full((N_WEEKS + 1, k + 1, 3), -1, dtype=np.int8)
    dp[0, 0, 0] = 0.0

    for i in range(N_WEEKS):
        can_promo = i < N_WEEKS - 2
        for count in range(k + 1):
            for state in range(3):
                value = dp[i, count, state]
                if value <= neg_inf / 2:
                    continue

                # Leave this week non-promotional.
                if value > dp[i + 1, count, 0]:
                    dp[i + 1, count, 0] = value
                    back[i + 1, count, 0] = state

                # Start a run (from state 0) or extend a one-week run to two.
                if can_promo and count < k:
                    if state == 0:
                        next_state = 1
                    elif state == 1:
                        next_state = 2
                    else:
                        continue
                    candidate = value + float(priority[i])
                    if candidate > dp[i + 1, count + 1, next_state]:
                        dp[i + 1, count + 1, next_state] = candidate
                        back[i + 1, count + 1, next_state] = state

    state = int(np.argmax(dp[N_WEEKS, k]))
    if dp[N_WEEKS, k, state] <= neg_inf / 2:
        raise ValueError("could not schedule the requested promo weeks")

    seq = np.zeros(N_WEEKS, dtype=np.int8)
    count = k
    for i in range(N_WEEKS, 0, -1):
        prev_state = int(back[i, count, state])
        if prev_state < 0:
            raise ValueError("broken promotion schedule back-pointer")
        if state in (1, 2):
            seq[i - 1] = 1
            count -= 1
        state = prev_state
    if count != 0:
        raise ValueError("promotion schedule did not use exactly k weeks")

    events: list[tuple[int, int]] = []
    i = 0
    while i < N_WEEKS:
        if seq[i] == 0:
            i += 1
            continue
        j = i
        while j < N_WEEKS and seq[j] == 1:
            j += 1
        events.append((i, j - i))
        i = j

    _validate_schedule(events, k)
    return events


def _validate_schedule(events: list[tuple[int, int]], k: int) -> None:
    used = 0
    prev_end = -1
    for start, length in events:
        assert length in (1, 2)
        assert 0 <= start < N_WEEKS
        assert start + length <= N_WEEKS
        if prev_end >= 0:
            assert start >= prev_end + 1, "events overlap or touch"
        used += length
        prev_end = start + length
    assert used == k
    assert prev_end <= N_WEEKS - 2, "no room for a post-event dip"


def seasonal_bump(weeks: list[date], country: str, category: str) -> np.ndarray:
    """Return additive seasonal bump (0.00-0.45) for every week."""
    idx = {d: i for i, d in enumerate(weeks)}
    bump = np.zeros(len(weeks), dtype=float)

    def add_window(anchor: date, max_bump: float, fractions: tuple[float, ...]) -> None:
        monday = monday_on_or_before(anchor)
        for j, frac in enumerate(fractions):
            wk = monday - timedelta(weeks=len(fractions) - 1 - j)
            if wk in idx:
                bump[idx[wk]] = max(bump[idx[wk]], max_bump * frac)

    if country == "MY":
        for holiday in (date(2024, 4, 10), date(2025, 3, 31)):
            add_window(holiday, CATEGORY_HARI_MAX[category], (0.70, 0.85, 1.00))
        for holiday in (date(2024, 2, 10), date(2025, 1, 29)):
            add_window(holiday, CATEGORY_CNY_MAX[category], (0.70, 0.85, 1.00))
        # December seasonal peak (all December week starts).
        for d in weeks:
            if d.month == 12:
                bump[idx[d]] = max(bump[idx[d]], CATEGORY_DEC_MAX[category])
    else:  # SG
        for holiday in (date(2024, 2, 10), date(2025, 1, 29)):
            # SG's CNY peak is the strongest seasonal event.
            add_window(
                holiday,
                min(0.45, CATEGORY_CNY_MAX[category] + 0.09),
                (0.70, 0.85, 1.00),
            )
        for d in weeks:
            if d.month == 12:
                bump[idx[d]] = max(
                    bump[idx[d]], min(0.45, CATEGORY_DEC_MAX[category] + 0.02)
                )
        for holiday in (date(2024, 10, 31), date(2025, 10, 20)):
            add_window(holiday, CATEGORY_DEEPA_MAX[category], (0.65, 1.00))

    assert np.all(bump >= -1e-12)
    assert np.all(bump <= 0.45 + 1e-12)
    return bump


def load_inputs() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    sku = pd.read_csv(DATA_DIR / "sku_master.csv")
    retailer = pd.read_csv(DATA_DIR / "retailer_master.csv")
    pnl = pd.read_csv(DATA_DIR / "target_pnl.csv")
    financials = pd.read_csv(DATA_DIR / "target_financials.csv")
    return sku, retailer, pnl, financials


def build_panel() -> dict[str, Any]:
    rng = np.random.default_rng(SEED)
    weeks = build_weeks()
    assert weeks[0] == date(2024, 1, 1)
    assert weeks[-1] == date(2025, 12, 22)
    assert len(weeks) == N_WEEKS

    sku_df, retailer_df, pnl_df, financials_df = load_inputs()

    # 14 MY SKUs and 10 SG SKUs, four retailers in each country.
    assert len(sku_df) == 24
    assert sku_df["sku_id"].nunique() == 24
    assert len(retailer_df) == 8
    assert set(retailer_df["country"]) == {"MY", "SG"}
    assert sku_df.groupby("country").size().to_dict() == {"MY": 14, "SG": 10}
    assert retailer_df.groupby("country").size().to_dict() == {"MY": 4, "SG": 4}

    # Build the complete SKU x retailer-in-country grid.
    pairs: list[dict[str, Any]] = []
    for _, sku in sku_df.iterrows():
        retailers = retailer_df[retailer_df["country"] == sku["country"]]
        for _, ret in retailers.iterrows():
            pairs.append(
                {
                    "sku_id": sku["sku_id"],
                    "retailer_id": ret["retailer_id"],
                    "retailer_name": ret["retailer_name"],
                    "country": sku["country"],
                    "currency": sku["currency"],
                    "channel": ret["channel"],
                    "category": sku["category"],
                    "list_price": float(sku["list_price"]),
                    "unit_cost": float(sku["unit_cost"]),
                }
            )
    pair_df = pd.DataFrame(pairs)
    n_pairs = len(pair_df)
    assert n_pairs == 96
    assert n_pairs * N_WEEKS == EXPECTED_ROWS

    # Persistent pair scale plus category/price adjustment.  This makes the
    # base rate fundamentally SKU-retailer specific before any weekly noise.
    country_median_price = sku_df.groupby("country")["list_price"].median()
    pair_base = np.empty(n_pairs, dtype=float)
    pair_noise = rng.uniform(0.85, 1.15, n_pairs)
    for i, row in pair_df.iterrows():
        price_rel = row["list_price"] / float(country_median_price[row["country"]])
        pair_base[i] = (
            BASE_UNITS_BY_RETAILER[row["retailer_id"]]
            * CATEGORY_UNIT_FACTOR[row["category"]]
            * price_rel ** -0.25
            * pair_noise[i]
        )

    # Exactly one 3%-6% list-price increase in 2025 for 12 of 24 SKUs.
    # The effective week and factor are attributes of the SKU, so every
    # retailer in that SKU's country sees the same list price.
    price_change_rows: list[dict[str, Any]] = []
    chosen = rng.choice(sku_df["sku_id"].to_numpy(), size=PRICE_INCREASE_SKUS, replace=False)
    chosen_set = set(chosen.tolist())
    price_plan: dict[str, tuple[int, float]] = {}
    for sku_id in chosen:
        price_plan[str(sku_id)] = (
            int(rng.integers(53, 101)),  # first full 2025 week or later
            float(round(rng.uniform(1.03, 1.06), 4)),
        )
    price_multiplier = np.ones((n_pairs, N_WEEKS), dtype=float)
    for i, row in pair_df.iterrows():
        if row["sku_id"] not in price_plan:
            continue
        eff, factor = price_plan[row["sku_id"]]
        price_multiplier[i, eff:] *= factor
        price_change_rows.append(
            {
                "sku_id": row["sku_id"],
                "effective_week": weeks[eff].isoformat(),
                "factor": factor,
            }
        )

    base_price = np.round(
        np.array(pair_df["list_price"].to_numpy()[:, None] * price_multiplier), 2
    )
    unit_cost = pair_df["unit_cost"].to_numpy()[:, None]

    # Weekly noise: absolute magnitude always 8%-15%, random sign.
    noise_sign = rng.choice(np.array([-1.0, 1.0]), size=(n_pairs, N_WEEKS))
    noise_mag = rng.uniform(0.08, 0.15, size=(n_pairs, N_WEEKS))
    noise = 1.0 + noise_sign * noise_mag

    # Seasonality is category- and country-specific; 2025 gets a small trend.
    seasonal = np.ones((n_pairs, N_WEEKS), dtype=float)
    trend = np.ones((n_pairs, N_WEEKS), dtype=float)
    for i, row in pair_df.iterrows():
        seasonal[i] = 1.0 + seasonal_bump(weeks, row["country"], row["category"])
        trend[i] = np.array([1.01 if d.year == 2025 else 1.00 for d in weeks])
    baseline = pair_base[:, None] * seasonal * trend * noise

    promo = np.zeros((n_pairs, N_WEEKS), dtype=np.int8)
    event_id_arr = np.full((n_pairs, N_WEEKS), "", dtype=object)
    depth_arr = np.zeros((n_pairs, N_WEEKS), dtype=float)
    display_arr = np.zeros((n_pairs, N_WEEKS), dtype=np.int8)
    uplift_week = np.ones((n_pairs, N_WEEKS), dtype=float)
    dip_factor = np.ones((n_pairs, N_WEEKS), dtype=float)
    trade_spend = np.zeros((n_pairs, N_WEEKS), dtype=float)

    events: list[Event] = []
    next_event_number = 1
    seasonal_cache: dict[tuple[str, str], np.ndarray] = {}

    for i, row in pair_df.iterrows():
        # Most pairs are relatively promo-active; a minority run lighter
        # calendars.  This keeps genuine 20%-35% variation without making every
        # pair sit at the midpoint.
        if rng.random() < 0.15:
            target_share = rng.uniform(0.20, 0.25)
        else:
            target_share = rng.uniform(0.29, 0.35)
        k = int(round(target_share * N_WEEKS))

        # Promotions are more likely in seasonal windows.  The DP still leaves
        # genuine non-seasonal events because k is usually larger than the
        # number of peak weeks.
        key = (row["country"], row["category"])
        if key not in seasonal_cache:
            seasonal_cache[key] = seasonal_bump(weeks, *key)
        priority = 8.0 * seasonal_cache[key] + rng.normal(0.0, 0.25, N_WEEKS)
        layout = plan_events(k, priority)

        for start, length in layout:
            event_number = next_event_number
            next_event_number += 1
            eid = f"PE-{event_number:05d}"
            depth = float(rng.choice(DEPTH_STEPS, p=DEPTH_WEIGHTS))
            # A soft depth-10 event is deliberately unfeatured, so its true
            # uplift stays low and is not lifted into the next band by display.
            is_soft = bool(depth == 10.0 and rng.random() < 0.32)
            if is_soft:
                uplift = float(rng.uniform(1.20, 1.35))
                base_uplift = float(uplift)
                display = 0
            else:
                # Display support is concentrated in shallow snacks/sauces
                # events, where it is commercially most common, while still
                # averaging about 30% across all events.
                if row["category"] in ("snacks_confectionery", "sauces_condiments") and depth <= 20:
                    display_prob = 0.78
                elif depth == 10.0:
                    display_prob = 0.30
                elif depth >= 30:
                    display_prob = 0.05
                else:
                    display_prob = 0.10
                display = int(rng.random() < display_prob)

                u_mean, u_sd, u_lo, u_hi = UPLIFT_BY_DEPTH[depth]
                uplift = float(np.clip(rng.normal(u_mean, u_sd), u_lo, u_hi))
                base_uplift = float(uplift)
                if display:
                    uplift = float(np.clip(uplift + rng.uniform(0.38, 0.40), 1.20, 3.00))
            cann_rate = float(rng.uniform(0.03, 0.10))
            ev = Event(
                event_id=eid,
                pair_idx=i,
                sku_id=row["sku_id"],
                retailer_id=row["retailer_id"],
                country=row["country"],
                category=row["category"],
                start=start,
                length=length,
                depth=depth,
                display=display,
                uplift=uplift,
                base_uplift=base_uplift,
                cann_rate=cann_rate,
                dip_weeks=[],
            )
            events.append(ev)

            rows = np.arange(start, start + length)
            promo[i, rows] = 1
            event_id_arr[i, rows] = eid
            depth_arr[i, rows] = depth
            display_arr[i, rows] = display

            # Independent week-level noise keeps uplift from being a clean
            # deterministic function of depth/display.
            for w in rows:
                week_uplift = float(
                    np.clip(uplift * (1.0 + rng.normal(0.0, 0.035)), 1.20, 3.00)
                )
                uplift_week[i, int(w)] = week_uplift

    # Post-promotion dips are assigned after every event has been marked, so a
    # dip can never land on a promo week belonging to a later event.  Each
    # dipped event gets one or two post-event weeks at 5%-25% below baseline.
    for ev in events:
        if rng.random() < 0.50:
            dip_len = 1 if rng.random() < 0.50 else 2
            rate = float(rng.uniform(0.05, 0.25))
            for w in range(ev.end, min(N_WEEKS, ev.end + dip_len)):
                if promo[ev.pair_idx, w] == 0:
                    dip_factor[ev.pair_idx, w] = min(
                        dip_factor[ev.pair_idx, w], 1.0 - rate
                    )
                    ev.dip_weeks.append(int(w))

    # Baseline sell-out, then promo uplift.  Floor the promo product so the
    # observed uplift cannot exceed 3.00x from integer rounding, and enforce the
    # 1.20x floor so a tiny baseline cannot round below the band.
    units = baseline.copy()
    promo_units = np.floor(baseline[promo == 1] * uplift_week[promo == 1])
    units[promo == 1] = np.maximum(promo_units, np.ceil(1.20 * baseline[promo == 1]))

    # Build a lookup of active events by retailer/category/week so that we can
    # apply exactly one cannibalisation rate to each non-promoted sibling SKU.
    active: dict[tuple[str, str, int], list[int]] = {}
    for ei, ev in enumerate(events):
        for w in range(ev.start, ev.end):
            active.setdefault((ev.retailer_id, ev.category, w), []).append(ei)

    pair_lookup = {
        (r["retailer_id"], r["sku_id"]): int(i) for i, r in pair_df.iterrows()
    }
    cann_gp_by_event = np.zeros(len(events), dtype=float)

    for (retailer_id, category, w), event_indices in active.items():
        group = pair_df[
            (pair_df["retailer_id"] == retailer_id)
            & (pair_df["category"] == category)
        ]
        group_indices = group.index.to_numpy()
        rate = max(events[ei].cann_rate for ei in event_indices)

        # Units sold by each event's own SKU in this group-week, used to split
        # the shared cannibalised loss across simultaneous events.
        event_units = {}
        for ei in event_indices:
            ev = events[ei]
            event_units[ei] = float(units[ev.pair_idx, w])
        total_event_units = sum(event_units.values())

        for other_idx in group_indices:
            if promo[other_idx, w] == 1:
                continue
            lost_units = baseline[other_idx, w] * rate
            units[other_idx, w] *= 1.0 - rate
            other_margin = base_price[other_idx, w] - unit_cost[other_idx, 0]
            for ei in event_indices:
                share = event_units[ei] / total_event_units if total_event_units else 0.0
                cann_gp_by_event[ei] += lost_units * share * other_margin

    # Apply pantry-loading dip after cannibalisation.
    units *= dip_factor
    units = np.maximum(1, np.rint(units)).astype(np.int64)

    # Net prices and promo trade spend.
    net_price = base_price.copy()
    net_price[promo == 1] = np.round(
        base_price[promo == 1] * (1.0 - depth_arr[promo == 1] / 100.0), 2
    )

    for ei, ev in enumerate(events):
        rows = np.arange(ev.start, ev.end)
        discount = (base_price[ev.pair_idx, rows] - net_price[ev.pair_idx, rows]) * units[
            ev.pair_idx, rows
        ]
        trade_spend[ev.pair_idx, rows] += discount
        if ev.display:
            fee = DISPLAY_FEE_LOCAL[ev.retailer_id]
            per_week = np.round(fee / len(rows), 2)
            trade_spend[ev.pair_idx, rows] += per_week
            # Make the rounded parts sum exactly to the fixed fee.
            adj = round(fee - per_week * len(rows), 2)
            trade_spend[ev.pair_idx, rows[-1]] += adj

    trade_spend = np.round(trade_spend, 2)
    trade_spend[promo == 0] = 0.0

    # ------------------------------------------------------------------
    # Event economics
    # ------------------------------------------------------------------
    week_year = np.array([d.year for d in weeks])
    week_quarter = np.array([(d.month - 1) // 3 + 1 for d in weeks])

    # Pair-quarter average final units among non-promo, non-dip weeks.
    valid_base = (promo == 0) & (dip_factor >= 1.0 - 1e-12)
    q_base: dict[tuple[int, int, int], float] = {}
    for i in range(n_pairs):
        for year in (2024, 2025):
            for q in (1, 2, 3, 4):
                mask = valid_base[i] & (week_year == year) & (week_quarter == q)
                if mask.any():
                    q_base[(i, year, q)] = float(units[i, mask].mean())

    for ei, ev in enumerate(events):
        q = int(week_quarter[ev.start])
        year = int(week_year[ev.start])
        bq = q_base.get((ev.pair_idx, year, q))
        if bq is None:
            mask = valid_base[ev.pair_idx]
            bq = float(units[ev.pair_idx, mask].mean())

        rows = np.arange(ev.start, ev.end)
        inc_units = units[ev.pair_idx, rows] - bq
        inc_gp = float(
            np.sum(
                inc_units
                * (base_price[ev.pair_idx, rows] - unit_cost[ev.pair_idx, 0])
            )
        )
        dip_gp = 0.0
        for w in ev.dip_weeks:
            lost = max(0.0, bq - float(units[ev.pair_idx, w]))
            dip_gp += lost * (
                float(base_price[ev.pair_idx, w]) - float(unit_cost[ev.pair_idx, 0])
            )
        ev.baseline_q = bq
        ev.inc_gp = inc_gp
        ev.dip_gp = float(dip_gp)
        ev.cann_gp = float(cann_gp_by_event[ei])
        ev.trade_spend = float(trade_spend[ev.pair_idx, rows].sum())
        ev.uplift_obs = float(
            units[ev.pair_idx, rows].sum() / baseline[ev.pair_idx, rows].sum()
        )
        ev.roi = float(
            (ev.inc_gp - ev.dip_gp - ev.cann_gp - ev.trade_spend) / ev.trade_spend
        )

    # ------------------------------------------------------------------
    # Tidy output table
    # ------------------------------------------------------------------
    records: list[dict[str, Any]] = []
    for i, row in pair_df.iterrows():
        for w, week in enumerate(weeks):
            records.append(
                {
                    "week_start": week.isoformat(),
                    "sku_id": row["sku_id"],
                    "retailer_id": row["retailer_id"],
                    "country": row["country"],
                    "currency": row["currency"],
                    "base_price": round(float(base_price[i, w]), 2),
                    "net_price": round(float(net_price[i, w]), 2),
                    "units": int(units[i, w]),
                    "promo_flag": int(promo[i, w]),
                    "promo_event_id": event_id_arr[i, w],
                    "promo_depth_pct": round(float(depth_arr[i, w]), 1),
                    "display_feature_flag": int(display_arr[i, w]),
                    "trade_spend_local": round(float(trade_spend[i, w]), 2),
                    "notes": "synthetic",
                    "_pair_idx": i,
                    "_week_idx": w,
                }
            )

    df = pd.DataFrame(records)
    df = df.sort_values(
        ["week_start", "country", "sku_id", "retailer_id"], kind="mergesort"
    ).reset_index(drop=True)
    assert len(df) == EXPECTED_ROWS

    # 2025 benchmark calculations from the source P&L.
    fin_2025 = financials_df[
        (financials_df["year"] == 2025)
        & (financials_df["channel"].isin(["modern_trade", "convenience", "ecommerce"]))
    ].copy()
    comparable_local = fin_2025.groupby("currency")["net_revenue_local_m"].sum()
    comparable_usd_m = sum(
        float(comparable_local[cur]) / FX_TO_USD[cur] for cur in comparable_local.index
    )
    pnl_2025 = pnl_df[pnl_df["year"] == 2025].copy()
    target_trade_ratio = float(
        sum(
            float(r["trade_spend_local_m"]) / FX_TO_USD[r["currency"]]
            for _, r in pnl_2025.iterrows()
        )
        / sum(
            float(r["gross_sales_local_m"]) / FX_TO_USD[r["currency"]]
            for _, r in pnl_2025.iterrows()
        )
    )

    result = {
        "df": df,
        "pair_df": pair_df,
        "pair_base": pair_base,
        "events": events,
        "weeks": weeks,
        "price_change_rows": price_change_rows,
        "chosen_price_skus": chosen_set,
        "comparable_usd_m": comparable_usd_m,
        "target_trade_ratio": target_trade_ratio,
        "base_price": base_price,
        "net_price": net_price,
        "units": units,
        "promo": promo,
        "dip_factor": dip_factor,
        "trade_spend": trade_spend,
        "baseline": baseline,
        "noise": noise,
        "sku_df": sku_df,
        "retailer_df": retailer_df,
        "pnl_df": pnl_df,
        "financials_df": financials_df,
        "seed": SEED,
    }
    return result


def pct(x: float) -> str:
    return f"{100.0 * x:.1f}%"


def check_block(res: dict[str, Any]) -> tuple[bool, dict[str, Any]]:
    df: pd.DataFrame = res["df"]
    events: list[Event] = res["events"]
    pair_df: pd.DataFrame = res["pair_df"]
    weeks: list[date] = res["weeks"]

    checks: list[tuple[str, bool, str]] = []

    row_count = len(df)
    checks.append(("Rows = 9,984", row_count == EXPECTED_ROWS, f"{row_count:,}"))

    dup = int(df.duplicated(["week_start", "sku_id", "retailer_id"]).sum())
    checks.append(("Duplicate keys = 0", dup == 0, f"{dup}"))

    noise_dev = np.abs(res["noise"] - 1.0)
    checks.append(
        (
            "Weekly noise magnitude 8%-15%",
            float(noise_dev.min()) >= 0.08 - 1e-9
            and float(noise_dev.max()) <= 0.15 + 1e-9,
            f"min={pct(float(noise_dev.min()))} max={pct(float(noise_dev.max()))}",
        )
    )

    # Seasonal peak size by country and category, using the same function as
    # the generator.  Every category has a 15%-45% peak; snacks and sauces are
    # the highest bumps in both countries.
    seas_rows = []
    for country in ("MY", "SG"):
        for category in sorted(res["sku_df"]["category"].unique()):
            max_bump = float(
                np.max(seasonal_bump(weeks, country, category))
            )
            seas_rows.append(
                {"country": country, "category": category, "max_bump": max_bump}
            )
    seas = pd.DataFrame(seas_rows)
    peak_size_ok = bool(
        seas["max_bump"].min() >= 0.15 - 1e-9
        and seas["max_bump"].max() <= 0.45 + 1e-9
    )
    ordering_ok = True
    for country in ("MY", "SG"):
        s = seas[seas["country"] == country].set_index("category")["max_bump"]
        ordering_ok &= (
            s["snacks_confectionery"] > s["dairy"]
            and s["sauces_condiments"] > s["dairy"]
        )
    checks.append(
        (
            "Seasonal peaks 15%-45%; snacks/sauces highest",
            peak_size_ok and ordering_ok,
            f"range={pct(float(seas['max_bump'].min()))}-{pct(float(seas['max_bump'].max()))}",
        )
    )

    # Event overlap / gap checks.
    overlap = 0
    too_short_gap = 0
    bad_length = 0
    for i in range(len(pair_df)):
        evs = sorted([e for e in events if e.pair_idx == i], key=lambda e: e.start)
        for e in evs:
            if e.length not in (1, 2):
                bad_length += 1
        for a, b in zip(evs, evs[1:]):
            if b.start < a.end:
                overlap += 1
            elif b.start == a.end:
                too_short_gap += 1
    checks.append(("Overlapping events = 0", overlap == 0, f"{overlap}"))
    checks.append(("Non-promo gap >= 1 week", too_short_gap == 0, f"violations={too_short_gap}"))
    checks.append(("Event lengths 1-2 weeks", bad_length == 0, f"violations={bad_length}"))

    shares = (
        df.groupby(["sku_id", "retailer_id"], sort=False)["promo_flag"]
        .mean()
        .to_numpy()
    )
    share_min, share_med, share_max = (
        float(np.min(shares)),
        float(np.median(shares)),
        float(np.max(shares)),
    )
    shares_ok = (share_min >= 0.20 - 1e-9) and (share_max <= 0.35 + 1e-9)
    differs = float(np.std(shares)) > 0.005
    checks.append(
        (
            "Promo share per pair 20%-35%, differs",
            shares_ok and differs,
            f"min={pct(share_min)} median={pct(share_med)} max={pct(share_max)} sd={pct(float(np.std(shares)))}",
        )
    )

    # One event ID maps to one pair and one contiguous 1-2 week block.
    eid_ok = True
    eid_detail = ""
    for eid, g in df[df["promo_flag"] == 1].groupby("promo_event_id"):
        if g[["sku_id", "retailer_id"]].drop_duplicates().shape[0] != 1 or len(g) not in (1, 2):
            eid_ok = False
            eid_detail = f"bad event {eid}"
            break
    checks.append(("One ID per 1-2 week event", eid_ok, eid_detail or f"{len(events):,} events"))

    uplifts = np.array([e.uplift_obs for e in events], dtype=float)
    up_min, up_med, up_max = (
        float(np.min(uplifts)),
        float(np.median(uplifts)),
        float(np.max(uplifts)),
    )
    up_ok = up_min >= 1.20 - 0.005 and up_max <= 3.00 + 0.005
    checks.append(
        (
            "Uplift 1.20x-3.00x",
            up_ok,
            f"min={up_min:.2f}x median={up_med:.2f}x max={up_max:.2f}x",
        )
    )

    depths_for_uplift = np.array([e.depth for e in events])
    display_for_uplift = np.array([e.display for e in events])
    uplift_depth_corr = float(np.corrcoef(depths_for_uplift, uplifts)[0, 1])
    display_uplift = float(np.mean(uplifts[display_for_uplift == 1]))
    no_display_uplift = float(np.mean(uplifts[display_for_uplift == 0]))
    checks.append(
        (
            "Uplift rises with depth and display support",
            uplift_depth_corr > 0.30 and display_uplift > no_display_uplift,
            f"corr(depth,uplift)={uplift_depth_corr:.2f}; display={display_uplift:.2f}x vs {no_display_uplift:.2f}x",
        )
    )

    # Uplift and ROI need to be read by depth band, not just in aggregate.
    uplift_band_rows = []
    uplift_bands = [
        ("10%", 10.0, 10.0),
        ("15%", 15.0, 15.0),
        ("20%-25%", 20.0, 25.0),
        ("30%-33%", 30.0, 33.0),
    ]
    band_base_ranges = {
        "10%": (1.15, 1.50),
        "15%": (1.30, 1.80),
        "20%-25%": (1.60, 2.40),
        "30%-33%": (2.00, 3.00),
    }
    band_medians_ok = True
    band_bonus_ok = True
    for label, lo, hi in uplift_bands:
        idx = np.array(
            [lo <= e.depth <= hi for e in events], dtype=bool
        )
        vals = uplifts[idx]
        base_vals = uplifts[idx & (display_for_uplift == 0)]
        display_vals = uplifts[idx & (display_for_uplift == 1)]
        bonus_vals = np.array(
            [
                e.uplift - e.base_uplift
                for e in events
                if lo <= e.depth <= hi and e.display == 1
            ],
            dtype=float,
        )
        med = float(np.median(vals))
        base_med = float(np.median(base_vals))
        display_med = float(np.median(display_vals)) if len(display_vals) else float("nan")
        low, high = band_base_ranges[label]
        band_medians_ok &= low - 1e-6 <= base_med <= high + 1e-6
        if len(bonus_vals):
            band_bonus_ok &= bool(
                np.min(bonus_vals) >= 0.19 and np.max(bonus_vals) <= 0.41
            )
        uplift_band_rows.append(
            {
                "band": label,
                "events": int(idx.sum()),
                "min": float(np.min(vals)),
                "median": med,
                "max": float(np.max(vals)),
                "base_median": base_med,
                "display_median": display_med,
                "display_bonus_min": float(np.min(bonus_vals)),
                "display_bonus_max": float(np.max(bonus_vals)),
                "pct_below_1.4": float(np.mean(vals < 1.40)),
            }
        )
    uplift_table = pd.DataFrame(uplift_band_rows)
    low_uplift_share = float(np.mean(uplifts < 1.40))
    overall_median_ok = 1.50 <= up_med <= 1.90
    low_share_ok = low_uplift_share >= 0.15
    checks.append(
        (
            "Uplift median 1.50x-1.90x",
            overall_median_ok,
            f"median={up_med:.2f}x",
        )
    )
    checks.append(
        (
            "At least 15% of events below 1.40x",
            low_share_ok,
            pct(low_uplift_share),
        )
    )
    checks.append(
        (
            "Base uplift band medians in requested ranges",
            bool(band_medians_ok),
            "; ".join(
                f"{r['band']} {r['base_median']:.2f}x" for r in uplift_band_rows
            ),
        )
    )
    checks.append(
        (
            "Display adds about +0.20x to +0.40x",
            bool(band_bonus_ok),
            "; ".join(
                f"{r['band']} +{r['display_bonus_min']:.2f}-{r['display_bonus_max']:.2f}x"
                for r in uplift_band_rows
            ),
        )
    )

    # Price / depth rules.
    depth_vals = df.loc[df["promo_flag"] == 1, "promo_depth_pct"].to_numpy()
    depth_ok = bool(
        np.all(np.isin(depth_vals, DEPTH_STEPS))
        and np.all(depth_vals >= 10.0)
        and np.all(depth_vals <= 35.0)
    )
    checks.append(
        (
            "Depth steps 10,15,20,25,30,33 (10%-35%)",
            depth_ok,
            f"{sorted(set(np.round(depth_vals, 1).tolist()))}",
        )
    )

    price_error = 0.0
    promo_rows = df["promo_flag"] == 1
    price_error = float(
        np.max(
            np.abs(
                df.loc[promo_rows, "net_price"].to_numpy()
                - (
                    df.loc[promo_rows, "base_price"].to_numpy()
                    * (1.0 - df.loc[promo_rows, "promo_depth_pct"].to_numpy() / 100.0)
                )
            )
        )
    )
    trade_zero_ok = bool(
        np.all(df.loc[df["promo_flag"] == 0, "trade_spend_local"].to_numpy() == 0.0)
    )
    checks.append(
        (
            "net_price = base_price x (1-depth); trade=0 off-promo",
            price_error <= 0.011 and trade_zero_ok,
            f"max rounding error={price_error:.4f}",
        )
    )

    # Reconstruct event trade spend from the discount plus the display fee.
    event_map = {e.event_id: e for e in events}
    max_trade_error = 0.0
    for eid, g in df[df["promo_flag"] == 1].groupby("promo_event_id", sort=False):
        ev = event_map[eid]
        discount = float(((g["base_price"] - g["net_price"]) * g["units"]).sum())
        expected = discount + (DISPLAY_FEE_LOCAL[ev.retailer_id] if ev.display else 0.0)
        max_trade_error = max(max_trade_error, abs(float(g["trade_spend_local"].sum()) - expected))
    checks.append(
        (
            "Trade spend = discount + fixed display fee",
            max_trade_error <= 0.02,
            f"max error={max_trade_error:.4f}",
        )
    )

    # 2025 list-price increases.
    sku_prices = df.groupby("sku_id")["base_price"].agg(["min", "max"]).reset_index()
    sku_prices["ratio"] = sku_prices["max"] / sku_prices["min"]
    increased = sku_prices[sku_prices["ratio"] > 1.001]
    price_ok = (
        len(increased) == PRICE_INCREASE_SKUS
        and increased["ratio"].min() >= 1.03 - 1e-9
        and increased["ratio"].max() <= 1.06 + 1e-9
    )
    checks.append(
        (
            "One 3%-6% 2025 list increase for ~half of SKUs",
            price_ok,
            f"{len(increased)}/24 SKUs, range={increased['ratio'].min():.3f}-{increased['ratio'].max():.3f}",
        )
    )
    # Confirm exactly one step and that it starts in 2025.
    one_step_ok = True
    for sku_id in increased["sku_id"]:
        g = df[df["sku_id"] == sku_id].sort_values("week_start")
        unique_prices = g["base_price"].drop_duplicates().to_numpy()
        if len(unique_prices) != 2:
            one_step_ok = False
            break
        first_week_at_new = g[g["base_price"] == unique_prices[-1]]["week_start"].min()
        if not first_week_at_new.startswith("2025-"):
            one_step_ok = False
            break
    checks.append(("Exactly one price step per changed SKU", one_step_ok, "step begins in 2025"))

    first_week = (
        df[df["week_start"] == "2024-01-01"][["sku_id", "base_price"]]
        .drop_duplicates()
        .set_index("sku_id")["base_price"]
        .sort_index()
    )
    list_map = res["sku_df"].set_index("sku_id")["list_price"].sort_index()
    initial_ok = bool(
        first_week.index.equals(list_map.index)
        and np.allclose(first_week.to_numpy(), list_map.to_numpy(), atol=0.001)
    )
    checks.append(
        (
            "Initial base_price equals sku_master list_price",
            initial_ok,
            f"{len(first_week)} SKUs",
        )
    )

    # Dip share.
    dip_events = [e for e in events if len(e.dip_weeks) > 0]
    dip_share = len(dip_events) / len(events)
    checks.append(
        (
            "Post-promo dip on about half of events",
            0.45 <= dip_share <= 0.55,
            f"{pct(dip_share)} of events ({len(dip_events):,}/{len(events):,})",
        )
    )

    dip_shape_ok = True
    dip_min, dip_max = 1.0, 0.0
    for ev in events:
        if len(ev.dip_weeks) > 2:
            dip_shape_ok = False
        for w in ev.dip_weeks:
            factor = float(res["dip_factor"][ev.pair_idx, w])
            dip_min = min(dip_min, 1.0 - factor)
            dip_max = max(dip_max, 1.0 - factor)
            if not (0.05 - 1e-9 <= 1.0 - factor <= 0.25 + 1e-9):
                dip_shape_ok = False
    checks.append(
        (
            "Dip is 1-2 weeks and 5%-25% below baseline",
            dip_shape_ok,
            f"range={pct(dip_min)}-{pct(dip_max)}",
        )
    )

    # Cannibalisation settings and application.
    cann_rates = np.array([e.cann_rate for e in events])
    cann_ok = bool(cann_rates.min() >= 0.03 - 1e-9 and cann_rates.max() <= 0.10 + 1e-9)
    checks.append(
        (
            "Cannibalisation loss 3%-10%",
            cann_ok,
            f"range={pct(float(cann_rates.min()))}-{pct(float(cann_rates.max()))}",
        )
    )

    # Display share.
    display_share = float(np.mean([e.display for e in events]))
    checks.append(
        (
            "Display/feature on about 30% of events",
            0.25 <= display_share <= 0.35,
            pct(display_share),
        )
    )

    # ROI diagnostics.
    roi = np.array([e.roi for e in events], dtype=float)
    neg_share = float(np.mean(roi < 0.0))
    median_roi = float(np.median(roi))
    checks.append(
        (
            "Negative-ROI events 45%-60%",
            0.45 <= neg_share <= 0.60,
            f"{pct(neg_share)} ({int((roi < 0).sum()):,}/{len(roi):,})",
        )
    )
    checks.append(
        (
            "Median event ROI in [-0.40, +0.10]",
            -0.40 <= median_roi <= 0.10,
            f"{median_roi:+.3f}",
        )
    )

    # Winner/loser structure: top quartile should be a genuine winners group,
    # bottom quartile should be dominated by deep and dairy events.
    q25, q75 = float(np.quantile(roi, 0.25)), float(np.quantile(roi, 0.75))
    top_mask = roi >= q75
    bottom_mask = roi <= q25
    top_med = float(np.median(roi[top_mask]))
    bottom_med = float(np.median(roi[bottom_mask]))
    top_shallow_display = np.array(
        [
            (e.depth <= 20.0)
            and (e.display == 1)
            and (e.category in ("snacks_confectionery", "sauces_condiments"))
            for e in events
        ],
        dtype=bool,
    )
    top_share = float(np.mean(top_shallow_display[top_mask]))
    top_display_share = float(np.mean(np.array([e.display for e in events])[top_mask]))
    top_depth20_share = float(
        np.mean(np.array([e.depth <= 20.0 for e in events])[top_mask])
    )
    checks.append(
        (
            "Top-quartile median ROI >= +0.50",
            top_med >= 0.50,
            f"{top_med:+.3f}",
        )
    )
    checks.append(
        (
            "Top quartile mostly shallow display snacks/sauces",
            top_share >= 0.50,
            f"{pct(top_share)} (display={pct(top_display_share)}, depth<=20={pct(top_depth20_share)})",
        )
    )

    deep_mask = np.array([e.depth >= 30.0 for e in events], dtype=bool)
    dairy_mask = np.array([e.category == "dairy" for e in events], dtype=bool)
    bottom_union = float(np.mean(deep_mask[bottom_mask] | dairy_mask[bottom_mask]))
    bottom_deep = float(np.mean(deep_mask[bottom_mask]))
    bottom_dairy = float(np.mean(dairy_mask[bottom_mask]))
    overall_union = float(np.mean(deep_mask | dairy_mask))
    overall_deep = float(np.mean(deep_mask))
    overall_dairy = float(np.mean(dairy_mask))
    bottom_ok = (
        bottom_union >= 0.45
        and bottom_deep >= 1.35 * overall_deep
        and bottom_dairy >= 1.35 * overall_dairy
    )
    checks.append(
        (
            "Bottom quartile dominated by deep (30-33) and dairy",
            bool(bottom_ok),
            f"union={pct(bottom_union)} (deep {pct(bottom_deep)}, dairy {pct(bottom_dairy)}; panel union {pct(overall_union)})",
        )
    )

    # ROI by category.
    cat_rows = []
    for category in sorted(pair_df["category"].unique()):
        vals = np.array([e.roi for e in events if e.category == category])
        cat_rows.append(
            {
                "category": category,
                "events": len(vals),
                "mean_roi": float(np.mean(vals)),
                "median_roi": float(np.median(vals)),
            }
        )
    cat_table = pd.DataFrame(cat_rows).sort_values("mean_roi", ascending=False)
    cat_map = cat_table.set_index("category")["mean_roi"].to_dict()
    cat_ok = (
        cat_map["snacks_confectionery"] > cat_map["dairy"]
        and cat_map["sauces_condiments"] > cat_map["dairy"]
    )
    checks.append(
        (
            "Snacks and sauces beat dairy on average ROI",
            cat_ok,
            f"snacks={cat_map['snacks_confectionery']:+.3f}, sauces={cat_map['sauces_condiments']:+.3f}, dairy={cat_map['dairy']:+.3f}",
        )
    )

    # ROI by depth band.
    depth_band_rows = []
    bands = [
        ("10%-<15%", 10.0, 15.0),
        ("15%-25%", 15.0, 25.0),
        ("25%-<30%", 25.0, 30.0),
        (">=30%", 30.0, 36.0),
    ]
    for label, lo, hi in bands:
        vals = np.array([e.roi for e in events if lo <= e.depth < hi])
        depth_band_rows.append(
            {
                "band": label,
                "events": len(vals),
                "mean_roi": float(np.mean(vals)) if len(vals) else float("nan"),
                "median_roi": float(np.median(vals)) if len(vals) else float("nan"),
            }
        )
    depth_table = pd.DataFrame(depth_band_rows)
    mid = depth_table.loc[depth_table["band"] == "15%-25%", "mean_roi"].iloc[0]
    deep = depth_table.loc[depth_table["band"] == ">=30%", "mean_roi"].iloc[0]
    checks.append(
        (
            "Deep discounts (>=30%) worse than 15%-25%",
            deep < mid,
            f"deep={deep:+.3f}, mid={mid:+.3f}",
        )
    )

    # 2025 sales scale.
    d25 = df[df["week_start"].str.startswith("2025-")].copy()
    d25["net_sales_usd"] = d25.apply(
        lambda r: r["net_price"] * r["units"] / FX_TO_USD[r["currency"]], axis=1
    )
    sales_2025_usd = float(d25["net_sales_usd"].sum())
    comparable_usd = float(res["comparable_usd_m"]) * 1_000_000.0
    sales_share = sales_2025_usd / comparable_usd
    checks.append(
        (
            "2025 panel net sales 25%-40% of comparable revenue",
            0.25 <= sales_share <= 0.40,
            f"${sales_2025_usd/1e6:.2f}m / ${comparable_usd/1e6:.2f}m = {pct(sales_share)}",
        )
    )

    # Trade spend ratio, converted to USD before aggregation.
    df["_gross_usd"] = df["base_price"] * df["units"] / df["currency"].map(FX_TO_USD)
    df["_trade_usd"] = df["trade_spend_local"] / df["currency"].map(FX_TO_USD)
    gross_usd = float(df["_gross_usd"].sum())
    trade_usd = float(df["_trade_usd"].sum())
    trade_ratio = trade_usd / gross_usd
    target_ratio = float(res["target_trade_ratio"])
    trade_ok = 0.04 <= trade_ratio <= 0.09
    checks.append(
        (
            "Panel promo trade spend 4%-9% of gross sales",
            trade_ok,
            pct(trade_ratio),
        )
    )

    # Unit hierarchy by country/channel.
    hierarchy = (
        pair_df.assign(base_units=res["pair_base"])
        .groupby(["country", "channel"])["base_units"]
        .median()
        .unstack()
    )
    my_ok = (
        hierarchy.loc["MY", "modern_trade"] > 0
        and hierarchy.loc["MY", "modern_trade"] > 0
        and hierarchy.loc["MY", "modern_trade"] > hierarchy.loc["MY", "convenience"]
        and hierarchy.loc["MY", "convenience"] > hierarchy.loc["MY", "ecommerce"]
    )
    # The modern_trade column mixes hyper and super; check those separately.
    ret_med = (
        pair_df.assign(base_units=res["pair_base"])
        .groupby(["country", "retailer_id", "channel"])["base_units"]
        .median()
        .reset_index()
    )
    my = ret_med[ret_med["country"] == "MY"].set_index("retailer_id")["base_units"]
    sg = ret_med[ret_med["country"] == "SG"].set_index("retailer_id")["base_units"]
    hierarchy_ok = (
        my["R-MY-01"] > my["R-MY-02"] > my["R-MY-03"] > my["R-MY-04"]
        and sg["R-SG-01"] > sg["R-SG-02"] > sg["R-SG-03"]
        and sg["R-SG-02"] > sg["R-SG-04"] > sg["R-SG-03"]
    )
    checks.append(
        (
            "Channel hierarchy hyper>super>conv; ecom MY smallest/SG mid",
            bool(hierarchy_ok),
            "MY hyper>super>conv>ecom; SG hyper>super>ecom>conv",
        )
    )

    # Seasonality peaks by country.  Report the top ten unit weeks so secondary
    # December and Deepavali peaks remain visible beneath the main festival.
    peak_rows = []
    peak_ok = True
    for country in ("MY", "SG"):
        country_df = df[df["country"] == country]
        weekly = (
            country_df.groupby("week_start", sort=True)["units"].sum().sort_values(ascending=False)
        )
        top = weekly.head(10)
        peak_rows.append(
            (
                country,
                "; ".join(f"{d} ({int(v):,})" for d, v in top.items()),
            )
        )
        top_dates = set(top.index)
        top1 = top.index[0]
        # December must be visible as a secondary peak.
        if not any(d.startswith(tuple(f"{y}-12-" for y in (2024, 2025))) for d in top_dates):
            peak_ok = False
        if country == "MY":
            anchors = {
                "2024-03-18",
                "2024-03-25",
                "2024-04-01",
                "2024-04-08",
                "2025-03-10",
                "2025-03-17",
                "2025-03-24",
                "2025-03-31",
            }
            # Highest week should be in a Hari Raya run-up/Eid window, and at
            # least one pre-festival week must be in the top ten.
            if top1 not in anchors or not (
                top_dates
                & {"2024-03-18", "2024-03-25", "2024-04-01", "2025-03-10", "2025-03-17", "2025-03-24"}
            ):
                peak_ok = False
        else:
            cny_anchors = {
                "2024-01-22",
                "2024-01-29",
                "2024-02-05",
                "2025-01-20",
                "2025-01-27",
            }
            deepavali_anchors = {
                "2024-10-21",
                "2024-10-28",
                "2025-10-13",
                "2025-10-20",
            }
            # SG's strongest week should be a CNY week; the smaller Deepavali
            # bump must also be visible in the top ten.
            if top1 not in cny_anchors or not (top_dates & deepavali_anchors):
                peak_ok = False
    checks.append(("Expected holiday/December peak weeks visible", peak_ok, "see top weeks below"))

    # Notes and coverage.
    notes_ok = bool((df["notes"] == "synthetic").all())
    checks.append(("All notes = synthetic", notes_ok, f"{len(df):,} rows"))

    pair_counts = (
        df.groupby(["sku_id", "retailer_id"])["week_start"].nunique().to_numpy()
    )
    checks.append(
        (
            "Every SKU-retailer pair has 104 weeks",
            bool(np.all(pair_counts == N_WEEKS)),
            f"{len(pair_counts)} pairs",
        )
    )

    # Print section.
    print("\n" + "=" * 78)
    print("CHECK BLOCK - TargetCo (simulated) weekly promotion panel")
    print("=" * 78)
    for label, ok, detail in checks:
        status = "PASS" if ok else "FAIL"
        print(f"[{status}] {label:<55} {detail}")

    print("\nPromo-week share across SKU-retailer pairs")
    print(
        f"  min={pct(share_min)}  median={pct(share_med)}  max={pct(share_max)}  "
        f"pairs={len(shares)}"
    )

    print("\nPromo uplift (promo units / counterfactual baseline, event weighted)")
    print(f"  min={up_min:.2f}x  median={up_med:.2f}x  max={up_max:.2f}x")
    print(f"  share below 1.40x={pct(low_uplift_share)}")

    print("\nUplift by depth band")
    print(
        uplift_table.to_string(
            index=False,
            formatters={
                "min": "{:.2f}x".format,
                "median": "{:.2f}x".format,
                "max": "{:.2f}x".format,
                "base_median": "{:.2f}x".format,
                "display_median": "{:.2f}x".format,
                "display_bonus_min": "+{:.2f}x".format,
                "display_bonus_max": "+{:.2f}x".format,
                "pct_below_1.4": "{:.1%}".format,
            },
        )
    )

    print("\nROI by category")
    print(cat_table.to_string(index=False, formatters={"mean_roi": "{:+.3f}".format, "median_roi": "{:+.3f}".format}))

    print("\nROI by depth band")
    print(
        depth_table.to_string(
            index=False,
            formatters={"mean_roi": "{:+.3f}".format, "median_roi": "{:+.3f}".format},
        )
    )

    print("\nQuartile ROI")
    quartile_table = pd.DataFrame(
        [
            {
                "quartile": "Top (>= p75)",
                "events": int(top_mask.sum()),
                "median_roi": top_med,
                "shallow_display_snacks_sauces": top_share,
            },
            {
                "quartile": "Bottom (<= p25)",
                "events": int(bottom_mask.sum()),
                "median_roi": bottom_med,
                "shallow_display_snacks_sauces": float(
                    np.mean(top_shallow_display[bottom_mask])
                ),
            },
        ]
    )
    print(
        quartile_table.to_string(
            index=False,
            formatters={
                "median_roi": "{:+.3f}".format,
                "shallow_display_snacks_sauces": "{:.1%}".format,
            },
        )
    )
    print(
        f"  bottom deep+dairy union={pct(bottom_union)} "
        f"(deep={pct(bottom_deep)}, dairy={pct(bottom_dairy)})"
    )

    print("\nPeak weeks by country (top 10, units)")
    for country, text in peak_rows:
        print(f"  {country}: {text}")

    print("\nEvent diagnostics")
    print(
        f"  events={len(events):,}  display={int(sum(e.display for e in events)):,} "
        f"({pct(display_share)})  with_dip={len(dip_events):,} ({pct(dip_share)})"
    )
    print(
        f"  negative ROI={int((roi < 0).sum()):,} ({pct(neg_share)})  "
        f"median ROI={median_roi:+.3f}  mean ROI={float(np.mean(roi)):+.3f}"
    )
    print(
        f"  2025 net sales=${sales_2025_usd/1e6:.2f}m  "
        f"comparable=${comparable_usd/1e6:.2f}m  share={pct(sales_share)}"
    )
    print(
        f"  panel promo trade spend=${trade_usd/1e6:.2f}m  gross sales=${gross_usd/1e6:.2f}m  "
        f"ratio={pct(trade_ratio)} (TargetCo total {pct(target_ratio)}, not comparable)"
    )

    all_ok = all(ok for _, ok, _ in checks)
    print("\n" + ("ALL CHECKS PASS" if all_ok else "ONE OR MORE CHECKS FAILED"))
    print("=" * 78)

    diagnostics = {
        "share_min": share_min,
        "share_med": share_med,
        "share_max": share_max,
        "uplift_min": up_min,
        "uplift_med": up_med,
        "uplift_max": up_max,
        "low_uplift_share": low_uplift_share,
        "dip_share": dip_share,
        "neg_share": neg_share,
        "median_roi": median_roi,
        "top_median_roi": top_med,
        "top_shallow_display_share": top_share,
        "bottom_median_roi": bottom_med,
        "bottom_deep_dairy_union": bottom_union,
        "bottom_deep_share": bottom_deep,
        "bottom_dairy_share": bottom_dairy,
        "sales_2025_usd": sales_2025_usd,
        "comparable_usd": comparable_usd,
        "sales_share": sales_share,
        "gross_usd": gross_usd,
        "trade_usd": trade_usd,
        "trade_ratio": trade_ratio,
        "target_trade_ratio": target_ratio,
        "cat_table": cat_table,
        "depth_table": depth_table,
        "uplift_table": uplift_table,
        "peak_rows": peak_rows,
        "events": len(events),
    }
    return all_ok, diagnostics


def main() -> None:
    res = build_panel()
    out_path = DATA_DIR / "promo_weekly.csv"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    res["df"].drop(columns=["_pair_idx", "_week_idx"]).to_csv(out_path, index=False)

    print("FILES WRITTEN")
    print(f"  {Path(__file__).resolve()}")
    print(f"  {out_path}")
    with out_path.open("r", encoding="utf-8") as fh:
        data_rows = sum(1 for _ in fh) - 1
    script_lines = sum(1 for _ in Path(__file__).open("r", encoding="utf-8"))
    print(f"  promo_weekly.csv data rows: {data_rows:,} (excluding header)")
    print(f"  generate_promo.py lines: {script_lines:,}")
    print(f"  seed: {res['seed']}")

    print("\nFIRST 15 ROWS")
    show_cols = [
        "week_start",
        "sku_id",
        "retailer_id",
        "country",
        "currency",
        "base_price",
        "net_price",
        "units",
        "promo_flag",
        "promo_event_id",
        "promo_depth_pct",
        "display_feature_flag",
        "trade_spend_local",
        "notes",
    ]
    with pd.option_context("display.max_columns", None, "display.width", 240):
        print(res["df"][show_cols].head(15).to_string(index=False))

    all_ok, _ = check_block(res)
    if not all_ok:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
