# Method

## 1. Scope and label

This is an illustrative commercial due diligence analysis of a simulated packaged-food company, TargetCo, in Singapore and Malaysia. It examines the market, TargetCo’s position, category profit pools, promotions and possible improvement levers. It covers dairy, snacks and confectionery, noodles and convenience, sauces and condiments, and bakery and breakfast. Periods run from 2021 to 2025, with forecasts from 2026 to 2030.

The label for this work is: “Illustrative CDD on public data and a simulated target, synthetic sales data, illustrative assumptions. No primary interviews were conducted. Not investment advice.”

## 2. Data and checks

Public inputs include household expenditure surveys, household counts, food consumer prices, exchange rates, listed-company disclosures, retail information and regulation records. Source tabs retain identifiers, periods and bases, checked against source records and workbook figures. Peer fiscal years vary and are labelled by reporting period. Peer figures come from company reports and stock-exchange filings; any row marked SECONDARY would be excluded from every figure, and none remains.

TargetCo financials, products, retailers and weekly promotions are synthetic. They describe a simulated business, not the wider market. Financial totals are tied to the simulated profit-and-loss inputs. Promotion event counts, calculations, summaries and classes are checked. The copied workbook has 301 Checks rows, all PASS. Checks show calculations tie to inputs, not that synthetic observations represent the market.

## 3. Market size

For each country, category and year, the top-down estimate is household count × 12 × the sum of monthly household spend in relevant survey groups multiplied by each group’s in-scope share. Local-currency estimates are converted using that year’s exchange rate. Growth is quoted in local currency because exchange rates affect US-dollar growth.

Singapore’s detailed 2023 survey is the item anchor. Dairy uses “Milk, other dairy products and eggs” less eggs. Snacks includes biscuits and cookies, chocolate and cocoa, ice cream, and sugar confectionery. Noodles includes macaroni, noodles and pasta, and ready-made food. Sauces use salt, condiments and sauces. Bakery includes bread, cakes and pastries, and breakfast cereals.

Malaysia publishes broader groups, so the in-scope shares are proxied from Singapore’s item mix. Milk, cheese and eggs use the dairy share. Bread and other cereals exclude rice and are split among bakery, noodles and snacks. The sugar, chocolate and confectionery group supplies a snacks share. Food products not elsewhere classified are split between noodles and sauces. This last split is the weakest proxy and drives Malaysian noodles and sauces. Each proxy is tested 25% below and above its base.

Where survey anchors are missing, spend per household follows the country’s food consumer-price index, holding real spend flat. Singapore anchors on 2023. Malaysia uses 2022 and 2024 directly. Its 2021 value scales back from 2022 and 2025 scales forward from 2024. The 2023 spend and household counts are geometric means of 2022 and 2024. Malaysian survey-base household counts multiply spend per household; mid-year estimates are used only for growth. This avoids using a larger, incompatible population series.

There is no independent second market size because public peer market shares are unavailable. Dividing peer revenue by an assumed share, or one derived from this estimate, would be circular. Reconciliation is a plausibility test. Peer revenue is adjusted for an in-scope share and divided by one minus an assumed 25% trade margin to approximate shelf sales. Trade margin is judged at 20–30%. Nestlé’s in-scope share is 40% because its revenue includes beverages. Malaysian peer coverage is 31.2% overall and 65.4% for dairy. Dutch Lady and Farm Fresh alone imply about two-thirds of the dairy estimate. Farm Fresh includes exports, schools and restaurants, so the result warns that household dairy may be understated. It is not a replacement market size. Coverage above 50% is flagged, and above 100% fails.

## 4. Profit pools and margins

A category profit pool is market size multiplied by an assumed gross margin. Low, middle and high combined pools are USD 1.135bn, USD 1.492bn and USD 1.737bn. Dairy uses peer gross margins from 29.7% to 32.1%. Snacks uses 17.8% to 26.6%. Categories without a direct peer margin use the broader observed range of 17.8% to 32.1%. These are illustrative gross-profit pools. No channel-level market pool is claimed because a public channel split was not found.

## 5. Promotion returns

ROI = (incremental gross profit − dip gross profit − cannibalised gross profit − trade spend) ÷ trade spend. The baseline is mean units for the same SKU and retailer in the promotion’s start quarter, excluding promotion weeks and the two weeks after a promotion. If no eligible week remains, the full-period mean over valid weeks is used and flagged. This fallback is used by 122 of 2,103 promotions.

Incremental gross profit is promoted-week units above baseline multiplied by unit margin. Dip gross profit covers the following two weeks, stopping at the next promotion. Cannibalised gross profit estimates lost sales among other non-promoted SKUs in the same category and retailer. Overlapping events split the loss by promoted units, and a week can be dip for only one event. Unit margin is base price less unit cost. Trade spend already includes discounts on promoted units and display fees, so net price in the margin would count the discount twice.

The full calculation finds 57.5% of promotions loss-making. Without dip and neighbouring-product losses, 42.8% are loss-making. Using net-price margin, which counts the discount twice, gives 76.6%. Dip and cannibalisation are noisy estimates. Flooring each estimated loss at zero prevents apparent gains from offsetting losses and therefore overstates deductions and promotion losses. The loss pattern is partly built into the synthetic data generator and is not a market finding.

## 6. Value plan

Promotion cells are selected on 2024 and tested on 2025 to avoid choosing and measuring on the same year. Donors are dairy 20%, 25%, 30% and 33%; bakery 30% and 33%; noodles 30% and 33%. Receivers are snacks 10%, 15%, 20% and 25%; sauces 10%, 15% and 20%; noodles 10%. Donors are 27.66% of 2025 promotion spend. The pattern persists partly because the synthetic generator uses fixed rules, so real results may be less stable.

Low, base and high judgement settings are share of donor spend moved (40%, 60%, 80%), response kept (70%, 80%, 90%), realisation (50%, 65%, 80%), large-pack price rise (3%, 4%, 5%), price elasticity (−2.0, −1.6, −1.2), yearly running cost (USD 0.4m, 0.3m, 0.3m), one-off cost (USD 0.8m, 0.6m, 0.6m), and EBITDA multiple (8, 9, 10). Less than all donor spend is moved because some deep promotions are retailer commitments that cannot be dropped in a year. Response is reduced for diminishing returns. Realisation allows for retailer pushback, timing and execution. The large-pack rise closes part of the per-100g gap but remains below the small pack. Elasticity is an assumed branded-food range, not measured on this panel. Running cost covers an analyst and pricing tool shared across two countries. One-off cost covers setup, data work and retailer renegotiation. The multiple is illustrative and has no market source.

The price-pack base includes only large-pack sales never on promotion, preventing overlap with promotion reallocation. Ignoring volume gained by small packs understates this lever. The ceiling with no haircuts is USD 2.886m. Net annual uplift is USD −0.123m low, USD 0.490m base and USD 1.405m high. Results depend on synthetic sales and judgement settings.

## 7. Limits

No primary interviews were conducted and the target panel is simulated. Malaysian shares use Singapore survey item shares as proxies, with the weakest assumptions in noodles and sauces. Peer coverage suggests Malaysian dairy may be understated; implied share suggests Singapore sauces may be understated. Singapore’s household survey excludes non-residents. Peer reporting periods and business scopes differ. Promotion loss estimates are noisy, and generator rules create patterns that may not persist in real data. Forecasts and value-plan results depend on assumptions rather than observed outcomes.

## 8. Rebuild

Order matters: promotions, model, recalculation, deck, tests. The model builder writes formulas without stored results, so the workbook must be recalculated in LibreOffice or Excel before the deck reads it.

```powershell
python -m pip install -r requirements.txt
python analysis/promo_effectiveness.py --repo-root .
python analysis/build_model.py
New-Item -ItemType Directory -Force model/recalculated | Out-Null
& 'C:\Program Files\LibreOffice\program\soffice.com' --headless --convert-to xlsx --outdir model/recalculated model/cdd_model.xlsx
Move-Item model/recalculated/cdd_model.xlsx model/cdd_model.xlsx -Force
Remove-Item model/recalculated
python scripts/build_deck.py --workbook model/cdd_model.xlsx --out deck
python -m pytest -q
```

`scripts/fetch_public.py` compares the public figures with their official sources and changes no data file.
