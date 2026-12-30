# Safaricom PLC (NSE: SCOM) - equity valuation

An independent equity valuation of Safaricom PLC, Kenya's largest listed company, built the way a
sell-side analyst would build an initiation: three-statement history, a five-year forecast, a
sum-of-the-parts DCF, trading comparables, a dividend-discount cross-check, sensitivity tables and a
research note. Every historical and market number is sourced; every forecast assumption is written
down with its reason.

**Interactive version:** https://blessedmasai-safaricom-valuation.vercel.app (move WACC, terminal
growth, margins, capex and the Ethiopia case and watch the target price change).

> Independent student project by Blessed Masai. Not investment advice.

## Headline (prices at the 29 Dec 2026 close)

| | |
|---|---|
| Rating | **HOLD** |
| Target price (fair value at 31 Dec 2026) | **KES 32.33** |
| Current price | KES 33.55 |
| Upside / (downside) | **-3.6%** |
| WACC (Kenya, KES) | 16.51% (cost of equity 18.12%) |
| Terminal growth | 6.0% |
| Kenya enterprise value | KES 1,417.8bn |
| DCF range (WACC ±1pp, g ±1pp) | KES 27.66 - 39.17 |
| Trading comps range | KES 24.68 - 35.11 |
| Dividend discount model | KES 24.89 |
| Published analyst targets (context only) | KES 38.25 - 53.00, mean 45.21 |

Rating rule: Buy if upside is above +15%, Sell below -10%, otherwise Hold.

**The story in one line:** Kenya is priced about right and Ethiopia is a free option. The Kenya
business alone supports roughly the current price; Ethiopia's base-case enterprise value (KES 53.3bn)
does not yet cover its KES 63.5bn of net debt, so it adds nothing in the base case and KES 0.68 a
share in the bull case. The gap between our target and the KES 45 consensus is mostly the discount
rate, not the forecasts: our FY27E revenue (KES 479.7bn) and EPS (KES 2.98) sit close to consensus
(KES 478.5bn, KES 2.94).

## Method

1. **History, FY2022-FY2026 and H1 FY2027.** Group P&L, balance sheet and cash flow plus Kenya and
   Ethiopia segments from Safaricom's results booklets and annual reports (latest presentation of each
   year, so restatements are picked up). Ratios: growth, EBITDA/EBIT margins, M-PESA share of revenue,
   ROE, ROIC, capex intensity, cash conversion, net debt with and without leases, net debt/EBITDA,
   payout and dividend cover.
2. **Forecast, FY2027-FY2031 (Kenya).** FY2027 is anchored to management guidance (Kenya EBIT KES
   195-199bn, group capex KES 64-70bn) and the H1 FY2027 run-rate (+12.5% revenue). Growth then fades
   towards long-run nominal GDP; margins are held flat at 44%.
3. **Sum of the parts.**
   - *Kenya:* free cash flow to the firm, FCFF = EBIT x (1 - 30%) + D&A - capex - new leases,
     discounted at a KES WACC with mid-period timing from the 31 Dec 2026 valuation date. Only the
     second half of FY2027 counts, because net debt is taken at 30 Sep 2026.
   - *Ethiopia:* loss-making and five years old, so valued separately in bear/base/bull scenarios
     (EBITDA less capex, exit EV/EBITDA at the peer median, a 22.0% discount rate built from the
     Ethiopia country risk premium). Equity is floored at zero (limited liability) and multiplied by
     Safaricom's 54.09% effective interest; the other 45.91% belongs to Vodacom, Sumitomo, BII and IFC.
4. **WACC.** Risk-free = KES 10-year yield 12.50% less Kenya's default spread 6.37% (the yield already
   carries Kenya's default risk); beta 0.86; mature ERP 4.23% + Kenya country risk premium 9.71%;
   pre-tax cost of debt 10.40% (Safaricom's 2025 green bond); weights at market value with leases and
   the licence payable counted as debt. Four alternative treatments are shown side by side, from
   14.83% (KES yield + mature ERP) to 21.94% (stacking the full country premium on the KES yield,
   which counts country risk twice and is shown but not used).
5. **Terminal growth** 6.0% = IMF long-run Kenya inflation (5%) + 1% real, well below the WACC.
6. **Equity bridge.** Kenya EV - Kenya net debt (incl. leases and licence payable, KES 129.9bn)
   + Safaricom's share of Ethiopia equity + associates/JV at book (KES 7.5bn) = equity value
   KES 1,295.4bn, / 40.07bn shares = KES 32.33.
7. **Cross-checks.** Comparables (MTN Group, Airtel Africa, MTN Nigeria; Vodacom shown but excluded
   because it is Safaricom's parent shareholder and its trailing P/E is distorted), a two-stage
   dividend discount model, sensitivity grids (WACC x g, EBIT margin x WACC) and a football field.

## What is in the repo

| Path | What |
|---|---|
| `scomval/` | Python package: data loaders, assumption register, ratios, forecast, WACC, DCF, Ethiopia scenarios, comps, DDM, Excel builder, charts, research note |
| `data/financials.json` | Historical financials with page references for every figure |
| `data/market.json` | Share price, yields, country risk, beta, peers, analyst targets, with sources |
| `data/supplementary.json` | Ownership, segment net debt, Ethiopia funding and other sourced extras |
| `models/Safaricom_Valuation_Model.xlsx` | Excel model with live formulas: change a blue input on *Assumptions* and the target price moves |
| `reports/Safaricom_Equity_Research_Note.pdf` / `.docx` | 4-page initiation note |
| `reports/figures/` | Football field and Kenya profile charts |
| `outputs/results.json` | Every number the engine computes |
| `outputs/excel_check.json` | Cell-by-cell comparison of the recalculated workbook with Python |
| `tests/` | pytest suite |
| `LEARN.md` | Beginner's guide to everything in this model, with interview questions |

## How to run

```bash
pip install -r requirements.txt
python scripts/build_all.py          # model, Excel, charts, research note (+ PDF on Windows with Office)
python scripts/build_all.py --no-office   # skip the Excel/Word steps (Linux, macOS, CI)
pytest -q
```

On Windows with Microsoft Office, `build_all.py` also opens the workbook in Excel, recalculates every
formula and compares 851 cells with the Python engine (last run: 0 mismatches; target price, WACC
and EV agree to the cent), then exports the note to PDF with Word.

To change an assumption, edit `scomval/assumptions.py` (every input there has its reasoning beside
it) or change the blue cells on the workbook's *Assumptions* sheet.

## Checks

- Historical figures in the workbook equal `financials.json` (over 400 cells).
- Statements reconcile each year (EBITDA - D&A = EBIT, and so on).
- The DCF is recomputed independently in the tests and matches the engine.
- WACC > terminal growth is enforced; the DCF refuses to run otherwise.
- The centre of each sensitivity grid equals the base case.
- Excel's own recalculation matches Python on 851 cells.
- FY2027 forecasts sit inside management guidance (Kenya EBIT 199.0bn vs 195-199bn; Ethiopia EBIT
  -13.8bn vs -15 to -12bn; group EBIT 185.2bn vs 180-187bn; group capex 67.0bn vs 64-70bn).
- The web demo's JavaScript matches the Python engine on 900 slider combinations.

## Data sources

Safaricom's results booklets, investor presentations, press releases and annual reports FY2022 to
H1 FY2027 (https://www.safaricom.co.ke, investor relations). They are not stored in this repo because
they are Safaricom's copyright; `data/sources/README.md` lists every document with its link.
Market data: AFX and MyStocks (price), Kingdom Securities (52-week range), Central Bank of Kenya and
Trading Economics (yields), Aswath Damodaran's country risk table (Jan 2026), IMF World Economic
Outlook (Oct 2026), StockAnalysis (peer multiples, consensus), PwC tax summaries, Rock Investment
Bank (beta, published target). Full links are in `data/market.json`.

## Limitations

- **Segment data is thin.** Kenya and Ethiopia report revenue, EBITDA, EBIT and capex, but not full
  balance sheets. Kenya net debt comes from the H1 FY2027 investor presentation; Ethiopia's is the
  group figure less Kenya's.
- **Simplifications.** Group eliminations and holding-company costs (about 0.4% of FY26 revenue) are
  ignored; working capital is held flat; Ethiopia pays no tax in the forecast; leases, the licence
  payable and associates are taken at book value. The target is a fair value at 31 Dec 2026, not
  rolled forward 12 months.
- **IAS 29.** Ethiopia was reported under hyperinflation accounting until 30 Jun 2025. Forecasts
  exclude it, as Safaricom's guidance does; the DCF works on cash flows, so it is unaffected.
- **Country risk is the biggest judgement.** The defensible cost-of-equity treatments give KES 30.08
  to KES 38.73 a share; stacking the full country premium on the KES yield gives KES 20.98, and Rock
  Investment Bank's 19.44% WACC gives KES 25.06. The base case is argued, not proved; the
  alternatives are in the workbook's *WACC* sheet and the demo.
- **Beta** is a single published estimate (Bloomberg adjusted, 1-year weekly vs the NSE 20, via Rock
  Investment Bank); no 5-year beta was available for SCOM.
- Analyst targets and peer multiples are third-party data used for context only.

## License

Code: MIT (see `LICENSE`). Safaricom's documents and third-party market data remain the property of
their owners.
