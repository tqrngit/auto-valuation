# auto-valuation

Give it a stock ticker and it builds a banker-style Excel valuation model from the company's SEC filings:

```bash
python main.py AAPL --peers MSFT GOOGL META AMZN
```

This produces `output/AAPL_valuation.xlsx`, which has six tabs: **Summary · Assumptions · Historicals · DCF · Sensitivity · Comps**.
Every calculation in the workbook is a **live Excel formula**. If you change an input on the Assumptions tab, the DCF, both sensitivity grids, the comps-implied prices and the summary all update.

![DCF tab](docs/img/dcf.png)

<details><summary>More screenshots: Summary, Sensitivity, Comps, Assumptions, Historicals</summary>

![Summary](docs/img/summary.png)
![Sensitivity](docs/img/sensitivity.png)
![Comps](docs/img/comps.png)
![Assumptions](docs/img/assumptions.png)
![Historicals](docs/img/historicals.png)

</details>

A sample output is checked in at [`examples/AAPL_valuation.xlsx`](examples/AAPL_valuation.xlsx). Open it in Excel or Google Sheets. openpyxl doesn't store calculated values, and the file tells Excel to recalculate on open, so previewers that don't calculate (such as macOS Quick Look) show blank formula cells.

**New to valuation, or prepping for interviews?** Read [`docs/INTERVIEW_GUIDE.md`](docs/INTERVIEW_GUIDE.md). It explains every accounting and valuation step in this model the way a banking technical interview would test it.

---

## Quick start

```bash
pip install -r requirements.txt
export SEC_USER_AGENT="Your Name your.email@example.com"   # SEC asks every client to identify itself
python main.py AAPL --peers MSFT GOOGL META AMZN
```

| Option | Default | Meaning |
|---|---|---|
| `ticker` | required | Target company |
| `--peers T1 T2 ...` | none | 4-5 peer tickers for the comps tab (the median EV/EBITDA also sets the DCF exit multiple) |
| `-o PATH` | `output/<TICKER>_valuation.xlsx` | Output file |
| `--years N` | 6 | Fiscal years of history (one extra prior year is pulled for the change in NWC) |
| `--erp` | 0.055 | Equity risk premium |
| `--terminal-growth` | 0.025 | Perpetuity growth rate |
| `--price`, `--beta`, `--rf` | fetched | Override the market inputs |
| `--refresh` | off | Ignore the cache and download again |

## What's in the workbook

| Tab | Contents |
|---|---|
| **Summary** | A football-field table: DCF (perpetuity), DCF (exit multiple), comps EV/EBITDA and comps P/E. Each shows low, base and high values against the current price. Also has the colour legend and data notes. |
| **Assumptions** | Every driver of the model. Revenue growth, EBIT margin, D&A %, capex %, NWC % and tax rate by projection year, each with the 3-year historical average beside it for reference. Also the CAPM inputs, capital structure, terminal growth, exit multiple and the mid-year convention toggle. |
| **Historicals** | 6-7 fiscal years as reported in XBRL (blue), plus calculated margins, EBITDA, operating NWC and change in NWC (black). Hover over any blue cell to see the XBRL tag it came from. Missing values are shaded with a note. |
| **DCF** | Revenue → EBIT → NOPAT → + D&A − capex − ΔNWC → unlevered FCF. Then discount factors with the mid-year convention, the WACC build via CAPM, terminal value by both methods side by side, the EV → equity bridge, implied share price, and cross-checks (implied exit multiple and implied perpetuity growth). |
| **Sensitivity** | Two 5×5 grids of implied share price: WACC × terminal growth, and WACC × exit multiple. Every cell is a closed-form formula that re-runs the DCF, so no Excel Data Table is needed. A check cell confirms the centre of each grid equals the DCF tab. |
| **Comps** | The target (grey, linked to the model) plus the peers: price, diluted shares, market cap, debt, cash, EV, revenue, EBITDA, net income and EPS, giving EV/Revenue, EV/EBITDA, P/E and margin. Below the table are max, 75th percentile, mean, median, 25th percentile and min, and the target's implied share price at the 25th percentile, median and 75th percentile. |

**Formatting conventions:** blue font = hard-coded input, black = formula, green = link to another tab, yellow fill = an input the tool couldn't source, which you fill in by hand. Numbers are in $ millions, with negatives in parentheses and zeros shown as "-". Percentages use `0.0%`, multiples `0.0x` and per-share values `$0.00`. Everything is in Arial 10.

## How the data pipeline works

1. **Ticker → CIK.** SEC's `company_tickers.json` maps tickers to 10-digit Central Index Keys.
2. **Company facts.** `https://data.sec.gov/api/xbrl/companyfacts/CIK##########.json` returns every XBRL fact the company has filed. Requests send a `User-Agent` (set `SEC_USER_AGENT`), are spaced under SEC's 10 requests/second limit, and are cached in `.cache/`. Facts are kept for 24 hours and the ticker map for 7 days. Use `--refresh` to bypass the cache.
3. **Annual facts only.** Only facts from 10-K / 20-F / 40-F forms are kept. Durations must be 350-380 days, because a 10-K also contains quarterly figures. Balance-sheet facts are instants. When a number was restated, the most recently filed value wins, so history is on a consistent basis.
4. **Tag mapping with fallbacks.** Companies use different tags, and change them over time (ASC 606 replaced `SalesRevenueNet` with `RevenueFromContractWithCustomerExcludingAssessedTax`). Each line item therefore has a priority list, and tags are merged **per period**:

   | Line item | Tags tried, in order | If missing |
   |---|---|---|
   | Revenue | `RevenueFromContractWithCustomerExcludingAssessedTax`, `Revenues`, `SalesRevenueNet`, … | blank and flagged |
   | EBIT | `OperatingIncomeLoss` | pre-tax income + interest expense |
   | D&A | `DepreciationDepletionAndAmortization`, `DepreciationAndAmortization`, … `Depreciation` | blank and flagged |
   | Capex | `PaymentsToAcquirePropertyPlantAndEquipment`, `PaymentsToAcquireProductiveAssets`, … | blank and flagged |
   | ΔNWC | computed from the balance sheet: (`AssetsCurrent` − cash − ST investments) − (`LiabilitiesCurrent` − current debt) | flagged (banks have no classified balance sheet) |
   | Debt | `DebtCurrent`, or else `LongTermDebtCurrent` + `CommercialPaper` + `ShortTermBorrowings`; plus `LongTermDebtNoncurrent`, or else `LongTermDebt` − current portion | treated as 0 and flagged |
   | Cash | `CashAndCashEquivalentsAtCarryingValue` + `MarketableSecuritiesCurrent` / `ShortTermInvestments` | flagged |
   | Shares | `dei:EntityCommonStockSharesOutstanding` (summed across share classes) × diluted/basic ratio | diluted weighted-average shares |

5. **Graceful degradation.** A missing line item never raises an error. The cell is left blank and shaded, it gets a comment, and a "Data notes" entry is added to the Historicals and Summary tabs and printed by the CLI. If a peer ticker fails, it's skipped. For banks and insurers, the tool warns that an unlevered DCF isn't meaningful.
6. **Market data.** EDGAR has no prices, so the share price, the 10-year Treasury yield (`^TNX`) and 5 years of monthly returns come from Yahoo Finance's public chart endpoint. Beta is computed here as the regression slope against the S&P 500. If Yahoo is unreachable, the input cell turns yellow so you can fill it in.

---

## Walkthrough: Apple (AAPL), run on 11 Dec 2026

```text
$ python main.py AAPL --peers MSFT GOOGL META AMZN
[1/4] Pulling SEC XBRL financials for AAPL ...
      Apple Inc. (CIK 0000320193), fiscal years 2021-09-25 to 2026-09-26
[2/4] Market data (price, beta, risk-free rate) ...
      price      338.65
      beta       1.0839852166141535
      risk-free  0.04883
[3/4] Peers: MSFT, GOOGL, META, AMZN
[4/4] Writing output/AAPL_valuation.xlsx ...
```

**1. Historicals.** Apple's fiscal year ends in late September. FY2026 revenue was **$478.8bn**, up 15.1%. The 3-year CAGR from FY2023 ($383.3bn) is **7.7%**. EBIT margin rose from 29.8% to **33.0%**. D&A is about 2.8% of revenue and capex about 2.5%, so Apple barely reinvests in fixed assets relative to its size. Operating NWC is **negative** (−$40.9bn, or −8.5% of revenue). Apple collects cash from customers and holds payables well before it pays suppliers, so its suppliers are financing it.

**2. Assumptions (defaults).** Revenue growth starts at the 3-year CAGR (7.7%) and fades linearly to 3.0% by FY2031. EBIT margin is held at the 3-year average of 32.2%. D&A is 2.85% of revenue and capex 2.45%. NWC is −8.5% of revenue, the latest year's ratio. The cash tax rate is 18.9%, the 3-year average effective rate. All of these are blue inputs. In a real deal you'd replace them with your own view or broker consensus.

**3. Unlevered FCF.** FY2027E: revenue $515.7bn → EBIT $165.9bn → less 18.9% tax = NOPAT $134.5bn. Then add D&A of $14.7bn, subtract capex of $12.6bn, and add $3.2bn from NWC. NWC gets *more* negative as revenue grows, so working capital releases cash. The result is **UFCF of $139.7bn**, rising to **$166.0bn** by FY2031E.

**4. WACC.** Cost of equity = 4.88% + 1.08 × 5.5% = **10.8%**. XBRL has no interest-expense tag for Apple, so pre-tax cost of debt defaults to Rf + 100bp = 5.9%, which is 4.6% after tax. At market value, Apple is 98.4% equity ($4.94tn market cap against $80bn of debt), so **WACC is 10.7%**, almost entirely the cost of equity.

**5. Terminal value and price.**

| | Perpetuity growth (2.5%) | Exit multiple (17.9x peer median) |
|---|---|---|
| Sum of PV of FCF | $599bn | $599bn |
| PV of terminal value | $1,244bn | $2,339bn |
| Enterprise value | $1,843bn | $2,938bn |
| − debt + cash | −$80bn + $57bn | −$80bn + $57bn |
| **Implied share price** | **$124.71** | **$199.75** |
| TV as % of EV | 67% | 80% |
| Cross-check | implies a 9.5x exit multiple | implies 6.2% perpetual growth |

**6. Comps.** The peer medians are **17.9x EV/EBITDA** and **27.1x P/E**, against Apple at 28.9x and 37.7x. Those medians imply **$209** (EV/EBITDA) and **$243** (P/E) per share.

**7. Reading the result.** Every method lands below the **$338.65** share price, and that's the most useful thing the model tells you. It shows how much the market is paying beyond a mechanical forecast. A few points to make in an interview:

* The cross-checks disagree. The perpetuity method implies only a 9.5x terminal multiple, far below where Apple or its peers trade. The 17.9x exit multiple implies 6.2% growth *forever*. Neither assumption is safe. The truth depends on how long Apple can grow above GDP.
* The DCF is very sensitive to WACC. A 10.7% WACC is high for an AA+/Aaa-rated mega-cap: it comes from a 4.9% risk-free rate plus a 5.5% ERP. Many banks would use about 8-9% for Apple. Try `--erp 0.045` and see how far the price moves.
* Apple trades at a premium to its peers on both multiples, despite slower growth. That premium reflects buybacks, the stability of the ecosystem and its quality, none of which a 5-year forecast captures.
* Judgment calls change the answer. Counting Apple's $80bn of *long-term* marketable securities as cash would add about $5.50/share. The tool leaves them out by default (see the note on the Assumptions tab).
* A good next exercise is a **reverse DCF**: adjust the year-1 growth and EBIT margin inputs until the implied price matches $338.65, then ask whether those growth and margin figures are believable.

---

## Limitations (and what a banker would do instead)

* **FY, not LTM or calendarised.** Comps use each company's latest fiscal year, so Microsoft (June year-end) and Apple (September) aren't on the same period. A banker would compute LTM figures (last fiscal year + current YTD − prior YTD from the 10-Q) and calendarise them to December.
* **Leases, minority interest, preferred stock and equity investments** are left out of the EV bridge. Add them on the Assumptions tab if they're material.
* **Diluted shares** use the cover-page count × the reported diluted/basic ratio, not a full treasury stock method on the options and RSU schedule.
* **Not for financials.** Banks and insurers are flagged automatically; value them with P/E, P/TBV or a DDM instead.
* **Yahoo Finance** is an unofficial endpoint. Every market input can be overridden from the CLI or in the workbook.

## Project layout

```text
main.py                    CLI entry point
auto_valuation/edgar.py    SEC client: ticker→CIK, companyfacts, caching, XBRL tag mapping
auto_valuation/market.py   price, regression beta, risk-free rate (Yahoo Finance, cached)
auto_valuation/excel.py    openpyxl workbook builder: styles, formulas, all six tabs
tools/recalc.py            recalculates the workbook in pure Python and reports formula errors
tools/render_preview.py    renders sheets to PNG with headless Chrome (the README screenshots)
docs/INTERVIEW_GUIDE.md    the accounting and valuation logic, interview-style
examples/                  sample AAPL output
```

**Verification.** `pip install formulas`, then run `python tools/recalc.py output/AAPL_valuation.xlsx`. It evaluates every formula outside Excel. For the AAPL sample, all 859 formula cells evaluate with 0 errors, and the centre of each sensitivity grid ties exactly to the DCF tab. A JPM run with bank peers also builds with 0 errors and prints the warning that a DCF doesn't suit banks.

*Data: U.S. SEC EDGAR (public domain) and Yahoo Finance. This is an educational tool, not investment advice.*
