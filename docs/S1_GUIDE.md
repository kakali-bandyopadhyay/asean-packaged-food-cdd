# Build guide for the ASEAN packaged-food CDD

**Date** 23 December 2026

## Starting point and goal

The briefs called for a reproducible commercial due diligence model using public market and peer data alongside a clearly labelled simulated target. The goal was to assess market attractiveness, competitive position, promotion economics, value creation and key investment risks without representing simulated observations as market evidence.

## Build order

| Order | Workstream | Main output |
|---:|---|---|
| 1 | Promotions | Event economics, summary and ROI chart |
| 2 | Model | Linked workbook with sizing, target, value plan and risks |
| 3 | Recalculate | Formula results cached in Excel or LibreOffice |
| 4 | Deck | Presentation and one-pager |
| 5 | Tests | Calculation, data, deck and repository checks |

## Steps

| What | Why | Result | Committed |
|---|---|---|---|
| Keep public-source inputs and synthetic target data separate | Make evidence status visible | Inputs feed linked workbook tabs; synthetic sales are labelled | `eec60d6` |
| Estimate market size and test plausibility | Use available evidence without implying a false bottom-up check | Top-down estimate plus peer coverage flags | `eec60d6` |
| Calculate promotion returns | Include discount, dip and cannibalisation once each | 2,103 event results and grouped summary | `eec60d6` |
| Model spend reallocation and price-pack changes | Estimate a bounded improvement plan | Low, base and high EBITDA and value outcomes | `eec60d6` |
| Recalculate and run checks | Verify cached workbook values and outputs | 301 Checks rows pass in the supplied workbook | `eec60d6` |
| Add cover, question slide and section labels | Let a reader follow the deck without the workbook | 12 slides | `03d7fcb` |
| Recheck source rows before publishing | Replace figures that rested on aggregators or press reports | Four peer rows now rest on exchange filings; Malaysian retail totals and both halal rows checked at source; peer growth for two companies extended to 2025 | release commit |

## Diagrams

```mermaid
%%{init: {"theme":"base", "themeVariables":{"fontFamily":"Arial"}}}%%
flowchart LR
    A[Public sources] --> B[Market sizing]
    C[Synthetic sales] --> D[Promotion economics]
    A --> E[Peer and target analysis]
    B --> F[Value plan and risks]
    D --> F
    E --> F
    F --> G[Recommendation]
```

```mermaid
%%{init: {"theme":"base", "themeVariables":{"fontFamily":"Arial"}}}%%
flowchart LR
    A[Promotion weeks and baseline] --> B[Incremental gross profit]
    C[Two-week post-event sales] --> D[Dip gross profit]
    E[Other category SKUs] --> F[Cannibalised gross profit]
    B --> G[ROI]
    D --> G
    F --> G
    H[Trade spend] --> G
```

## Formula block

```text
Market size (local currency m)
  = households × 12 × Σ(monthly spend per household × in-scope share) ÷ 1,000,000

Promotion ROI
  = (incremental GP − dip GP − cannibalised GP − trade spend) ÷ trade spend

Spend reallocation gain
  = donor spend × share moved × [response kept × (1 + receiver ROI) − (1 + donor ROI)] × realisation

Price-pack gain
  = exposed MY snacks and SG sauces sales × margin-and-volume response × realisation

Net annual plan uplift
  = spend reallocation gain + price-pack gain − running cost
```

## Issues found and fixed in the model process

- Discount counted twice in the first ROI margin. Unit margin now uses base price less unit cost because trade spend already contains the discount.
- The 2023 estimate used 2024 rows twice. The market series now follows the documented survey-year interpolation.
- Market growth in USD was compared with company growth in local currency. The market comparisons now use local-currency growth.
- Tests were written to expect failures. Every check must now pass, and no test accepts a failed one.
- Typed values inside the value plan were replaced with linked values from source tabs.
- A risk chart showed the low case of the plan as a gain when it is a loss. The chart now keeps the sign, and a test checks it.
- The Singapore halal row said the law requires certification for any halal claim. The Act covers issuing certificates and using the halal mark, so the row was corrected.

The author directed and reviewed the work, made the investment decision, checked source figures against official publications and traced key results by hand. Code, briefs and a separate recalculation were produced with AI assistants under her direction.

## Scorecard

| Check | Result |
|---|---|
| Checks tab | 301 data rows, all PASS in the supplied workbook |
| Full test suite | 53 passed, 0 failed |

## Lessons

Keep regular-price unit margin separate from discounted net price when trade spend already includes the discount. Show synthetic-data patterns as properties of the panel. Treat peer coverage as a plausibility test when market shares are not public. Keep assumptions visible and testable.

## Next

Reconcile trade spend outside the observed promotion panel and validate customer-level share loss, product labelling exposure, dairy sizing and Singapore sauces sizing.

## Reproduce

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
