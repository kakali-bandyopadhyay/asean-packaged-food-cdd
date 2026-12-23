"""Typed, validated readers for the public and synthetic CDD input tables."""

from __future__ import annotations

from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
PUBLIC = ROOT / "data" / "public"
SYNTHETIC = ROOT / "data" / "synthetic"
YEAR_MIN = 2018
YEAR_MAX = 2030

SCHEMAS = {
    "macro_food_fx": ("public", ["id", "metric", "country", "year", "value", "unit", "currency", "source_name", "url", "publication_year", "page_or_table", "accessed_date"]),
    "manual_entries": ("public", ["id", "dataset", "metric", "country", "year", "value", "unit", "currency", "source_name", "url", "publication_year", "page_or_table", "accessed_date", "notes"]),
    "listed_peers": ("public", ["id", "company_name", "exchange", "ticker", "fiscal_year_end", "fiscal_year", "metric", "segment", "geography", "value", "unit", "currency", "source_name", "url", "publication_year", "page_or_table", "accessed_date", "notes"]),
    "retail_ecommerce": ("public", ["id", "dataset", "metric", "country", "year", "value", "unit", "currency", "source_name", "url", "publication_year", "page_or_table", "accessed_date", "notes"]),
    "regulation": ("public", ["id", "country", "topic", "measure", "description", "effective_date", "status", "applies_to_packaged_food", "source_name", "url", "publication_year", "accessed_date", "notes"]),
    "sku_master": ("synthetic", ["sku_id", "product_line", "category", "country", "pack_size_g", "pack_type", "list_price", "currency", "unit_cost", "gross_margin_pct", "halal_certified", "launch_year", "notes"]),
    "retailer_master": ("synthetic", ["retailer_id", "retailer_name", "country", "channel", "store_count", "notes"]),
    "target_financials": ("synthetic", ["year", "country", "category", "channel", "net_revenue_local_m", "currency", "gross_margin_pct", "notes"]),
    "target_pnl": ("synthetic", ["year", "country", "currency", "gross_sales_local_m", "trade_spend_local_m", "net_revenue_local_m", "cogs_local_m", "gross_profit_local_m", "a_and_p_local_m", "overheads_local_m", "ebitda_local_m", "notes"]),
    "promo_weekly": ("synthetic", ["week_start", "sku_id", "retailer_id", "country", "currency", "base_price", "net_price", "units", "promo_flag", "promo_event_id", "promo_depth_pct", "display_feature_flag", "trade_spend_local", "notes"]),
}

ROW_COUNTS = {"macro_food_fx": 131, "manual_entries": 39, "listed_peers": 84, "retail_ecommerce": 21, "regulation": 8, "sku_master": 24, "retailer_master": 8, "target_financials": 175, "target_pnl": 10, "promo_weekly": 9984}


class DataValidationError(ValueError):
    """Raised when an input table does not satisfy the P1 contract."""


def _load(name: str) -> pd.DataFrame:
    folder, expected_columns = SCHEMAS[name]
    path = (PUBLIC if folder == "public" else SYNTHETIC) / f"{name}.csv"
    if not path.is_file():
        raise DataValidationError(f"missing input file: {path}")
    frame = pd.read_csv(path, dtype="string", keep_default_na=False, encoding="utf-8-sig")
    if list(frame.columns) != expected_columns:
        raise DataValidationError(f"{path.name}: columns differ; expected {expected_columns}, got {list(frame.columns)}")
    expected_rows = ROW_COUNTS[name]
    if len(frame) != expected_rows:
        raise DataValidationError(f"{path.name}: expected {expected_rows} data rows, got {len(frame)}")

    id_column = "id" if "id" in frame else ("sku_id" if name == "sku_master" else "retailer_id" if name == "retailer_master" else None)
    if id_column:
        if frame[id_column].str.strip().eq("").any():
            raise DataValidationError(f"{path.name}: blank {id_column}")
        # Peer ids identify companies and intentionally recur across years. Validate
        # the observation key instead of rejecting those legitimate repeated ids.
        unique_columns = [id_column]
        if name == "listed_peers":
            unique_columns += ["fiscal_year", "metric", "segment", "geography"]
        if frame.duplicated(unique_columns).any():
            raise DataValidationError(f"{path.name}: duplicate observation key {unique_columns}")
    else:
        unique_keys = {
            "target_financials": ["year", "country", "category", "channel"],
            "target_pnl": ["year", "country"],
            "promo_weekly": ["week_start", "sku_id", "retailer_id"],
        }
        key = unique_keys.get(name)
        if key and frame.duplicated(key).any():
            raise DataValidationError(f"{path.name}: duplicate observation key {key}")

    if "country" in frame:
        allowed = {"SG", "MY"}
        if name == "regulation":
            allowed |= {"Singapore", "Malaysia"}
        invalid = sorted(set(frame["country"]) - allowed)
        if invalid:
            raise DataValidationError(f"{path.name}: unsupported countries {invalid}")

    year_column = "fiscal_year" if name == "listed_peers" else ("launch_year" if name == "sku_master" else "year" if "year" in frame else None)
    if year_column:
        year_text = frame[year_column].str.strip()
        year_present = year_text.ne("")
        years = pd.to_numeric(year_text[year_present], errors="coerce")
        year_floor = 1900 if year_column == "launch_year" else YEAR_MIN
        if years.isna().any() or not years.between(year_floor, YEAR_MAX).all():
            raise DataValidationError(f"{path.name}: {year_column} must be between {year_floor} and {YEAR_MAX}")
        frame[year_column] = pd.to_numeric(year_text, errors="coerce").astype("Int64")

    numeric_columns = {
        "macro_food_fx": ["value"], "manual_entries": ["year", "value"], "listed_peers": ["fiscal_year", "value"],
        "retail_ecommerce": ["year", "value"], "sku_master": ["pack_size_g", "list_price", "unit_cost", "gross_margin_pct", "launch_year"],
        "retailer_master": ["store_count"], "target_financials": ["year", "net_revenue_local_m", "gross_margin_pct"],
        "target_pnl": ["year", "gross_sales_local_m", "trade_spend_local_m", "net_revenue_local_m", "cogs_local_m", "gross_profit_local_m", "a_and_p_local_m", "overheads_local_m", "ebitda_local_m"],
        "promo_weekly": ["base_price", "net_price", "units", "promo_depth_pct", "trade_spend_local"],
    }.get(name, [])
    for column in numeric_columns:
        values = frame[column].astype("string").str.strip()
        blank_allowed = name in {"manual_entries", "retail_ecommerce"} and column == "value"
        numeric = pd.to_numeric(values.replace("", pd.NA), errors="coerce")
        invalid = numeric.isna() & values.ne("")
        if invalid.any() or (numeric.isna().any() and not blank_allowed):
            raise DataValidationError(f"{path.name}: {column} contains non-numeric values")
        if name in {"macro_food_fx", "manual_entries", "listed_peers", "retail_ecommerce"} and column == "value":
            if (numeric.dropna() <= 0).any():
                raise DataValidationError(f"{path.name}: {column} must be positive when present")
        frame[column] = numeric

    positive_columns = {
        "macro_food_fx": ["value"], "manual_entries": ["value"], "listed_peers": ["value"], "retail_ecommerce": ["value"],
        "sku_master": ["pack_size_g", "list_price", "unit_cost"],
        "target_financials": ["net_revenue_local_m"],
        "target_pnl": ["gross_sales_local_m", "net_revenue_local_m", "cogs_local_m"],
        "promo_weekly": ["base_price", "net_price", "units"],
    }.get(name, [])
    for column in positive_columns:
        values = frame[column].dropna()
        if (values <= 0).any():
            raise DataValidationError(f"{path.name}: {column} must be positive when present")

    return frame


def load_macro_food_fx() -> pd.DataFrame: return _load("macro_food_fx")
def load_manual_entries() -> pd.DataFrame: return _load("manual_entries")
def load_listed_peers() -> pd.DataFrame: return _load("listed_peers")
def load_retail_ecommerce() -> pd.DataFrame: return _load("retail_ecommerce")
def load_regulation() -> pd.DataFrame: return _load("regulation")
def load_sku_master() -> pd.DataFrame: return _load("sku_master")
def load_retailer_master() -> pd.DataFrame: return _load("retailer_master")
def load_target_financials() -> pd.DataFrame: return _load("target_financials")
def load_target_pnl() -> pd.DataFrame: return _load("target_pnl")
def load_promo_weekly() -> pd.DataFrame: return _load("promo_weekly")
