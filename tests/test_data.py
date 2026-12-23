from pathlib import Path
import sys

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from analysis import load_data
from scripts.fetch_public import records_for, request_url


@pytest.mark.parametrize("name", load_data.ROW_COUNTS)
def test_each_input_loader_returns_typed_table_with_expected_rows(name):
    table = getattr(load_data, f"load_{name}")()
    assert len(table) == load_data.ROW_COUNTS[name]
    assert list(table.columns) == load_data.SCHEMAS[name][1]
    assert all(str(dtype) != "object" for dtype in table.dtypes)


def test_my_food_subgroups_sum_to_division_total_within_one():
    entries = load_data.load_manual_entries()
    entries = entries[(entries["country"] == "MY") & entries["metric"].str.startswith("Mean monthly household consumption expenditure:")]
    for year in (2019, 2022, 2024):
        group = entries[entries["year"] == year]
        total = group[group["metric"].str.endswith("(division 01)")]["value"].iloc[0]
        subgroups = group[~group["metric"].str.endswith("(division 01)")]["value"].sum()
        assert abs(float(subgroups - total)) <= 1


def test_sg_2023_food_groups_sum_to_424_4():
    macro = load_data.load_macro_food_fx()
    group_ids = {
        "sg_hes_d_rice_and_cereal_products_2023", "sg_hes_d_meat_2023", "sg_hes_d_fish_and_seafood_2023",
        "sg_hes_d_milk_other_dairy_products_and_eggs_2023", "sg_hes_d_oils_and_fats_2023",
        "sg_hes_d_fruits_and_nuts_2023", "sg_hes_d_vegetables_2023",
        "sg_hes_d_sugar_confectionery_and_desserts_2023",
        "sg_hes_d_ready_made_food_and_other_food_products_n_e_c_2023",
    }
    food = macro[macro["id"].isin(group_ids)]
    assert len(food) == len(group_ids)
    assert float(food["value"].sum()) == pytest.approx(424.4, abs=1e-9)


def test_target_pnl_identities_hold():
    pnl = load_data.load_target_pnl()
    assert ((pnl["gross_sales_local_m"] - pnl["trade_spend_local_m"] - pnl["net_revenue_local_m"]).abs() < 0.001).all()
    assert ((pnl["net_revenue_local_m"] - pnl["cogs_local_m"] - pnl["gross_profit_local_m"]).abs() < 0.001).all()
    assert ((pnl["gross_profit_local_m"] - pnl["a_and_p_local_m"] - pnl["overheads_local_m"] - pnl["ebitda_local_m"]).abs() < 0.001).all()


def test_target_net_revenue_matches_financials_by_country_and_year():
    pnl = load_data.load_target_pnl().groupby(["country", "year"])["net_revenue_local_m"].sum()
    financials = load_data.load_target_financials().groupby(["country", "year"])["net_revenue_local_m"].sum()
    assert set(pnl.index) == set(financials.index)
    assert ((pnl - financials).abs() < 0.001).all()


def test_loader_rejects_bad_row_count(monkeypatch):
    monkeypatch.setattr(load_data, "ROW_COUNTS", {**load_data.ROW_COUNTS, "macro_food_fx": 132})
    with pytest.raises(load_data.DataValidationError, match="expected 132 data rows"):
        load_data.load_macro_food_fx()


def test_sg_parser_accepts_years_as_columns():
    payload = {"result": {"records": [{"item": "ready-made food", "2022": "11.2", "2023": "12.9"}]}}
    entry = {"metric": "household_food_expenditure"}
    assert records_for("datagovsg_datastore", payload, entry) == [('', 2022, 11.2), ('', 2023, 12.9)]


def test_population_parser_keeps_only_total_demographic_row():
    payload = [
        {"date": "2024-01-01", "sex": "both", "age": "overall", "ethnicity": "overall", "population": 34000000},
        {"date": "2024-01-01", "sex": "male", "age": "overall", "ethnicity": "overall", "population": 17000000},
        {"date": "2024-01-01", "sex": "both", "age": "0-4", "ethnicity": "overall", "population": 2000000},
    ]
    entry = {"metric": "population"}
    assert records_for("opendosm_api", payload, entry) == [('', 2024, 34000000.0)]


def test_annual_cpi_parser_accepts_year_frequency_and_food_filter():
    payload = [
        {"date": "2024-01-01", "division": "01", "index": 132.4},
        {"date": "2024-01-01", "division": "02", "index": 125.0},
    ]
    entry = {"metric": "food_cpi"}
    assert records_for("opendosm_api", payload, entry) == [('01', 2024, 132.4)]


def test_household_parser_reads_hh_profile_fields():
    payload = [{"date": "2024-01-01", "households": 8600000, "living_quarters": 9800000}]
    entry = {"metric": "households"}
    assert records_for("opendosm_api", payload, entry) == [('', 2024, 8600000.0)]
    sg_payload = {"result": {"records": [{"date": "2023", "households": "1500000"}]}}
    assert records_for("datagovsg_datastore", sg_payload, entry) == [('', 2023, 1500000.0)]


def test_my_population_registry_has_total_filters_and_annual_cpi_is_division_01():
    import json

    registry = json.loads((ROOT / "data/public/source_registry.json").read_text(encoding="utf-8"))
    by_id = {entry["series_id"]: entry for entry in registry}
    assert "my_population" not in by_id
    assert "sg_hes_decile_total" not in by_id
    assert by_id["my_cpi_food"]["dataset"] == "cpi_annual"
    assert by_id["my_cpi_food"]["params"]["filter"] == "01@division"
    assert by_id["my_households"]["dataset"] == "hh_profile"
    assert by_id["sg_hes_2023_detailed"]["dataset"] == "d_effc7e46e5f2bbdd1d3b4c5cfe261d3b"
    assert by_id["sg_resident_households"]["dataset"] == "d_edf8bb4773c25dd16b8b6875fd0b52da"
    assert by_id["sg_resident_households"]["method"] == "datagovsg_datastore"
    assert by_id["sg_hes_2023_detailed"]["years"] == [2023]
    assert by_id["sg_hes_2023_detailed"]["prefix"] == "sg_hes_d_"
    assert request_url(by_id["my_cpi_food"]).endswith("filter=01%40division")
