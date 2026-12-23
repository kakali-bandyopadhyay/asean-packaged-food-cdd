# Specification

## 1. Scenario (public wording)

A simulated investor is weighing an acquisition of **TargetCo (simulated)**, a mid-size packaged-food company selling in **Singapore and Malaysia**. Three questions:
1. Is the Singapore + Malaysia packaged-food market attractive (size, growth, profit pools, risks)?
2. Can TargetCo win (position vs listed peers, right-to-win)?
3. What value can be created after the deal – trade-promotion reallocation and price-pack levers – and what is it worth?
Answer: **Invest / Invest with conditions / Do not invest**, with the conditions stated.

**Scope:** packaged food, excluding beverages, fresh food and food service. Categories: dairy & dairy alternatives; snacks & confectionery; instant noodles & convenience meals; sauces, condiments & cooking aids; bakery & breakfast. Channels: modern trade (hyper/supermarkets), convenience, traditional trade, e-commerce. Years: actuals 2021–2025, forecast 2026–2030 (low / base / high).

**Labels everywhere:** "Illustrative CDD on public data and a simulated target, synthetic sales data, illustrative assumptions. No primary interviews were conducted. Not investment advice." Use "simulated" / "synthetic", never "fictional".

## 3. Data rules

**Public:** population, households, household expenditure on food (Singapore DOS Household Expenditure Survey; Malaysia DOSM Household Income & Expenditure Survey), CPI food, GDP per capita (World Bank/IMF), exchange rates (MAS / Bank Negara annual averages), retail/e-commerce indicators, relevant regulation (e.g. Healthier Choice Symbol, sugar-related measures, halal certification – JAKIM / MUIS), and annual-report figures for **6–8 listed packaged-food companies on SGX / Bursa Malaysia** (revenue, gross and EBITDA/operating margin, segment mix, SG/MY share of revenue where disclosed).
- Paywalled market sizes (Euromonitor, NielsenIQ etc.) are not used. If a figure is returned without a fetchable public URL, the row is dropped.
- Currency: keep the reported currency plus a USD column at the stated annual average rate.

**Synthetic:** realism rules stated up front in each prompt:
- target_financials.csv: 2021–2025 revenue by country × category × channel; gross margin by category 25–40%; total revenue USD 150–250m; Malaysia ≥55% of revenue; e-commerce 4–9% rising; no category growing in a straight line.
- sku_master.csv: 24 SKUs across the 5 categories, pack sizes, list prices in SGD/MYR at realistic points, halal flag (all MY SKUs certified), unit cost.
- retailer_master.csv: 4 retailers per country (2 hyper/super, 1 convenience, 1 e-commerce); no real retailer names.
- promo_weekly.csv: 104 weeks (2024–2025) × SKU × retailer: units, net price, promo flag, promo depth, trade spend, display/feature flag. Rules: promo weeks 20–35% per SKU-retailer (not uniform); uplift 1.2–3.0× varying by depth and display; post-promo dip in 1–2 following weeks on ~half of events; seasonality peaks around Chinese New Year and Hari Raya, plus year-end; **45–60% of events have negative incremental ROI** (median event ROI −0.40 to +0.10; clear top quartile with median ROI ≥ +0.5): realistic uplift 1.15–3.0x by depth band, median 1.5–1.9x; panel trade spend = promo discounts + display fees only (TargetCo total trade spend also covers listing fees, rebates and everyday support, so the two are not matched); some cannibalisation within category; no promo overlapping on the same SKU-retailer week; trade spend consistent with depth × units.
- One table per file; files include row counts, and IDs link across files.
- The validation script checks structure; realism is reviewed on the linked files.

## 4. Excel model tabs (D3)

README · Sources (all public rows, linked by ID) · Assumptions (every non-sourced input, blue, with rationale) · Sizing_TopDown (households × food spend × packaged share × category split, per country, per year) · Sizing_BottomUp (peer revenues in scope ÷ estimated peer share, cross-check) · Reconciliation (top-down vs bottom-up; gate ±15%, else explain on the tab) · Forecast (low/base/high CAGR drivers: volume, price/mix, channel shift) · Segments (category × channel × country, profit pool using peer margins) · Peers (benchmark table; growth, margins, mix; all from Sources) · Target (TargetCo financials, implied share, growth vs market) · RightToWin (scorecard: brand, distribution, cost position, halal, e-commerce readiness, portfolio fit – scores with evidence column) · Promo_Summary (reads outputs/promo_summary.csv) · Value_Bridge · Risks (red flags with likelihood/impact) · Checks (all PASS/FAIL).

As built: no public peer market shares exist, so an estimated share would have been circular. Sizing_BottomUp was replaced by a peer-coverage plausibility check on Reconciliation, and the ±15% gate is recorded as untestable. There is no market split by channel because no public Malaysian split was found.

Formula rules: no hard-coded numbers in formula cells; every input on Assumptions or Sources; units in headers; checks tab must recompute key totals independently (not reference the same cell).

## 5. Promo / RGM analysis (D4) – Part B

- Baseline: non-promo weekly units per SKU-retailer with a seasonality index (state method in METHOD.md; no ML required).
- Per event: incremental units, incremental gross profit, post-promo dip, cannibalisation (same category, same retailer), trade spend, **incremental ROI = (incremental GP − dip GP − cannibalised GP − trade spend) ÷ trade spend**.
- Classify events: keep / fix (depth or mechanic) / stop. Quartile chart of ROI.
- Levers (low/base/high): (1) reallocate trade spend from the bottom ROI quartile to the top; (2) price-pack architecture on 2 categories (pack-size/price-point gap, stated elasticity assumption). Output EBITDA uplift range for TargetCo.
- Value_Bridge: entry EBITDA → lever uplifts → run-rate EBITDA; illustrative value at a stated multiple range (assumption, labelled).
- Tests: a hand-calc fixture (3 events) with exact expected ROI; no-overlap check; dip and cannibalisation never double-counted; summary totals = recomputation.

## 6. Deck (D5) – cover, problem statement, then 10 slides with answer-first titles

1. Executive summary + investment view and conditions · 2. Market size and growth SG + MY (top-down vs bottom-up) · 3. Where the profit pools are (category × channel) · 4. Demand drivers and regulation · 5. Competitive landscape (peer benchmark) · 6. TargetCo position and right-to-win · 7. Trade-promotion effectiveness (ROI distribution, keep/fix/stop) · 8. Value-creation bridge (low/base/high) · 9. Risks and red flags · 10. Method, sources and limits (incl. "no primary interviews").
Every chart sources its data on the slide; figures in USD m with SGD/MYR where useful; rounding footnote.

## 9. Definition of done

- [x] Public docs and code firm-neutral and schedule-free: no target-firm names, requisition numbers, JD quotes, interview lines or personal schedule; listed-company names only with public-filing citations
  Evidence: word scan of every commit and of the text inside the deck, one-pager and workbook: no hits; listed companies cited to reports and filings.
- [x] Labelled as illustrative CDD on public data + simulated target + synthetic sales data; not investment advice; no primary interviews
  Evidence: README, deck cover, one-pager and case-study page.
- [x] Every public figure traceable to a Sources row with URL; no paywalled figures
  Evidence: source links in data/public; 88 macro rows matched by scripts/fetch_public.py, 5 more by hand; last open peer, retail and halal rows checked 24 December 2026. Hup Seng, and Apollo 2025, rest on copies of unaudited exchange filings.
- [x] Reconciliation within ±15% or explained; all Checks PASS; 3 hand-traces match
  Evidence: ±15% is untestable without public peer shares; peer coverage is reported instead. 301 of 301 checks pass; three hand-traces, no mismatch reported.
- [x] Clean clone from GitHub into a fresh venv: install, all tests pass, README quickstart runs
  Evidence: 24 December 2026: clone of a16ea5b from GitHub on Windows, new Python 3.12 environment, README steps run in full; 52 passed, 1 skipped (the private-term scan).
- [x] All-commit scan clean (firm/application terms, NDA client names, contact details, old handle, secrets); `git log --all --oneline -- .env` empty
  Evidence: private-term, contact-detail and key scan of every commit: no hits; .env history empty.
- [x] Tracked files checked for strays (.db, .zip, .xlsx temp files, .venv, generated outputs not meant for git)
  Evidence: tracked-file list read; the workbook, deck and promotion outputs are intended.
- [x] Case-study page: favicon test, absolute-link test, layout test pass; local check at full width / ~1024 / 390 px done; figures on the page match FINDINGS.md
  Evidence: 98 site checks pass; rendered at 1440, 1024 and 390 px with no sideways scroll or missing images; figures match docs/FINDINGS.md.
- [x] Portfolio card live with absolute links; Pages URL and card checked live after push
  Evidence: 24 December 2026: case-study page, Strategy card, one-page PDF and repository links opened signed out.
- [x] Independent review signs off
  Evidence: 24 December 2026: signed off after the clean-clone run. The reviewer also fixed some faults found in review, so this is not a fully separate review.
- [x] After going public: About description (not starting "Synthetic" or "personal prototype") + topics, MIT licence, walkthrough video opening on a title card
  Evidence: 24 December 2026: description, website link, 7 topics and MIT licence in place; 85-second video with a title card in README.md.
- [x] S1_GUIDE.md in the agreed format (steps What/Why/Result/Committed, scorecard, lessons, next), with diagrams; interview lines kept in a private file
  Evidence: docs/S1_GUIDE.md.
