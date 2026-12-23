# Singapore and Malaysia packaged food: commercial due diligence

## Question

Is this packaged-food market attractive, can TargetCo win, and what is its improvement plan worth?

**Answer: invest with conditions, at no premium.** The market is large and growing, but TargetCo is losing share and the improvement plan is small.

https://github.com/user-attachments/assets/e876ba7a-f4c9-4fd9-a693-ff90fb67d0aa

**Open the outputs:** [Deck, 12 slides](deck/cdd_deck.pptx) · [One-page summary](deck/cdd_one_pager.pdf) · [Excel model](model/cdd_model.xlsx) · [Case study](https://kakali-bandyopadhyay.github.io/case-studies/asean-packaged-food-cdd.html)

## Approach

Market size comes from household food spending in Singapore and Malaysia, tested against the sales of listed companies. TargetCo is simulated: its accounts, products and 2,103 promotions are synthetic. Each promotion's return is measured, weak and strong promotion types are picked on 2024 and tested on 2025, and the result feeds a low, base and high value plan and a risk register.

## Results

| Measure | Result |
|---|---:|
| Market, Singapore and Malaysia, 2025 | USD 7.4bn |
| TargetCo EBITDA, 2025 (synthetic) | USD 25.2m |
| Improvement plan, base case, a year (synthetic) | USD 0.5m |
| Value added by the plan, base case (synthetic) | USD 3.8m |

Conditions and evidence: [FINDINGS.md](docs/FINDINGS.md). Slides: [deck](deck/cdd_deck.pptx) and [one-page summary](deck/cdd_one_pager.pdf).

## Repo structure

| Folder | Contents |
|---|---|
| `data/public` | Public figures with a source link for every row |
| `data/synthetic` | Simulated TargetCo accounts, products, retailers and weekly sales |
| `analysis` | Promotion returns and the workbook builder |
| `model` | `cdd_model.xlsx`, with live formulas and 301 checks |
| `outputs` | Promotion results and chart |
| `deck` | Twelve slides (cover, question, answer, evidence, method) and a one-page summary |
| `scripts` | Data generators, source check and deck builder |
| `docs` | Findings, method, case study and build guide |
| `tests` | Data, calculation, workbook, deck and repository tests |

## Quickstart

Needs Python 3.12 or later and LibreOffice. In PowerShell, from the repository root:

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

## Method and limits

TargetCo and its sales are simulated. Malaysian category shares use Singapore item shares as proxies, especially uncertain for noodles and sauces. Peer coverage suggests Malaysian dairy may be understated, and Singapore sauces may be understated. No independent peer market shares, primary interviews or channel-level market split are available. Promotion and value-plan results depend on synthetic data and judgement settings.

Full method: [METHOD.md](docs/METHOD.md).

Illustrative CDD on public data and a simulated target, synthetic sales data, illustrative assumptions. No primary interviews were conducted. Not investment advice.
