# Expected CSV schemas

P1a macro data is collected from registered public machine-readable sources and nonblank manual entries. `macro_food_fx.csv` is long format with the columns `id, metric, country, year, value, unit, currency, source_name, url, publication_year, page_or_table, accessed_date`. Source labels are stripped of surrounding whitespace before matching. The Singapore data.gov.sg entries derive their id stems from a registry prefix and the normalized source-label slug, and only emit ids already present in `macro_food_fx.csv`. The detailed Singapore HES response has no year field and is fixed to 2023 by its registry entry. Conflicting duplicate observations for a derived id are printed and omitted.

Run `python scripts/fetch_public.py` to fetch ready registry entries and compare values by id with the curated macro CSV. Values are compared numerically with a relative tolerance of 1e-6. The report separates matches, differing values, ids not returned, and ids not covered by an API. Singapore food CPI remains marked `TO_FIND` and appears in the not-covered group. No command mode writes or replaces a CSV. `--offline` parses saved raw responses without network access. `--save-raw` saves unmodified responses under `data/public/raw/` and does not change CSV files. The registry excludes `sg_hes_decile_total` and `my_population` because they are not represented in the macro CSV.

Raw API responses are kept under `data/public/raw/`. Registry entries document method, endpoint, parameters, requested years, source-label prefixes or mappings, units, source, status and notes. Malaysia CPI and household registry periods include 2019 where available. Manual-entry rows with blank values are retained in `manual_entries.csv` and are not emitted by the comparison script.

Public file schemas are validated by `analysis/load_data.py`. Macro and manual-entry observations use `id, metric, country, year, value` alongside provenance fields. Listed peers use company ids that recur across years, so their observation key is `id, fiscal_year, metric, segment, geography`. Retail and regulation files retain their source-specific columns.

## Synthetic files

- `target_financials.csv` — Simulated TargetCo financials by year, country, category, and channel.
- `sku_master.csv` — Simulated product master.
- `retailer_master.csv` — Simulated generic retailer master with no real retailer names.
- `promo_weekly.csv` — Simulated weekly SKU-retailer promotion observations for 2024–2025.

`analysis/load_data.py` provides one typed pandas loader per CSV and checks its columns, observation keys, row count, country labels, supported year range, and numeric values. The loaders do not fill missing values or edit source files. `tests/test_data.py` covers input contracts, expenditure totals, Singapore food groups, TargetCo P&L identities, the net-revenue tie-out, and source parser behavior. `tests/test_fetch.py` covers slug-derived Singapore ids, duplicate conflicts, registry periods, and read-only comparison behavior.
