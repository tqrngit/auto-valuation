# Interview guide: every step of the model, explained

This guide follows the workbook from top to bottom. Each section covers **what** the step is, **why** it's done that way, **how** this tool does it, and the **interview questions** it sets up. The numbers come from the Apple run in the README.

---

## 1. Where the numbers come from: the three statements and XBRL

Every public US company files a **10-K** (annual) and **10-Qs** (quarterly) with the SEC. Since 2009 these filings have been tagged in **XBRL**, which labels each number with a standard concept such as `us-gaap:OperatingIncomeLoss`. EDGAR's `companyfacts` API returns all of those tagged facts as JSON.

The three statements, and what this model takes from each:

| Statement | What it measures | What we pull |
|---|---|---|
| **Income statement** | Performance over a *period* | Revenue, operating income (EBIT), pre-tax income, tax, net income, EPS, interest expense |
| **Balance sheet** | Position at a *point in time* | Current assets and liabilities, cash, investments, debt |
| **Cash flow statement** | Cash in and out over a period | D&A, capex |

This is why the code separates **duration** facts (which have a start and end date and must last about 12 months) from **instant** facts (a single date). A 10-K also contains the Q4-only numbers, so we filter on duration length, or we'd mix quarters into annual figures.

> **Q: Walk me through the three statements.**
> The income statement shows revenue, expenses and profit over a period, ending in net income. Net income flows to the top of the cash flow statement. There, non-cash items like D&A are added back and changes in working capital adjust for timing, which gives cash from operations. Investing activities (such as capex) and financing activities (debt, equity, dividends) give the net change in cash. That change, plus beginning cash, is the cash balance on the balance sheet. Net income also flows into retained earnings within shareholders' equity, which is why the balance sheet balances.

> **Q: Depreciation goes up by $10. Walk it through the statements (25% tax rate).**
> *Income statement:* operating income falls $10, tax falls $2.50, net income falls $7.50.
> *Cash flow statement:* net income is −$7.50 and D&A is added back +$10, so cash is **up $2.50** (the tax shield).
> *Balance sheet:* PP&E −$10 and cash +$2.50 means assets fall $7.50. Retained earnings fall $7.50, so liabilities and equity also fall $7.50, and the sheet balances.

---

## 2. Revenue, EBIT, D&A, EBITDA

* **EBIT** (operating income) is profit before interest and taxes. It belongs to *all* capital providers, because interest hasn't been paid to lenders yet. That makes it the right starting point for an **unlevered** DCF.
* **D&A** spreads the cost of past capex (depreciation) and acquired intangibles (amortization) over their useful lives. It's a non-cash expense: the cash left when the asset was bought.
* **EBITDA = EBIT + D&A.** It's a rough proxy for operating cash flow that's independent of capital structure and of depreciation policy, which is why EV/EBITDA is the workhorse comps multiple.

**In the tool:** EBIT comes from `OperatingIncomeLoss`. If that's missing, EBIT = pre-tax income + interest expense. This is how you'd back into it by hand, and it picks up non-operating items, which is why the tool flags it. D&A comes from the **cash flow statement**, because many companies bury depreciation inside COGS and SG&A on the income statement.

> **Q: Why might EBITDA be a misleading metric?**
> It ignores capex, so a capital-intensive business can look cheap on EV/EBITDA while generating little free cash flow. Compare Amazon (capex far above D&A) with Apple. It also ignores working capital needs and taxes. And because it's a non-GAAP figure, companies have room to define "adjusted EBITDA" generously.

---

## 3. Unlevered free cash flow

```
  EBIT
– Taxes on EBIT (EBIT × tax rate)
= NOPAT  (net operating profit after tax)
+ D&A                     (non-cash, add back)
– Capital expenditures    (cash spent on long-term assets)
– Increase in NWC         (cash tied up in operations)
= Unlevered free cash flow (UFCF)
```

* **Why tax EBIT rather than use actual tax?** Actual tax is reduced by the interest tax shield. In an unlevered DCF we want cash flows *as if the company had no debt*, and the benefit of debt goes into WACC instead, through the after-tax cost of debt. Counting it in both places would double-count it.
* **Why "unlevered"?** It's the cash available to *both* debt and equity holders. That's why it's discounted at WACC (a blended cost of both) and gives **enterprise value**.
* **Levered FCF** subtracts after-tax interest and net debt repayments. It belongs to equity only, is discounted at the **cost of equity**, and gives **equity value** directly.

**Apple FY2027E:** $165.9bn EBIT − $31.3bn tax = $134.5bn NOPAT, + $14.7bn D&A − $12.6bn capex + $3.2bn NWC release = **$139.7bn UFCF**.

> **Q: Walk me through a DCF.**
> Project unlevered free cash flow for 5-10 years, starting from revenue and margin assumptions: EBIT less taxes, plus D&A, less capex, less the increase in NWC. Calculate a terminal value for the years after the projection, using either the perpetuity growth method or an exit multiple. Discount the cash flows and the terminal value to today at WACC. Their sum is enterprise value. Subtract net debt (and other non-equity claims) to get equity value, then divide by diluted shares for an implied share price.

---

## 4. Net working capital

**Operating NWC = (current assets − cash − short-term investments) − (current liabilities − current debt)**

Cash and debt are removed because they're **financing** items. They show up in the EV-to-equity bridge instead, so leaving them in NWC would count them twice.

**Sign intuition**, the most common mistake in interviews:
* NWC **increases** (for example, receivables or inventory grow) → cash is **tied up** → **subtract** it from FCF.
* NWC **decreases** (for example, payables or deferred revenue grow) → cash is **released** → **add** it.

**Apple has negative NWC** (−$40.9bn). Apple collects from customers fast, turns inventory in days, and pays suppliers on long terms, so suppliers effectively fund its operations. As revenue grows, NWC becomes *more* negative, and that is a source of cash. Subscription businesses with large deferred revenue work the same way.

**In the tool:** projected NWC = revenue × NWC %, and the change each year flows into FCF. The default NWC % is the **latest** year's ratio, not an average. The base-year NWC is the actual balance, so starting from a different ratio would create a fake one-time cash swing in year 1.

> **Q: A company starts selling on 90-day terms instead of 30. What happens to FCF?**
> Receivables rise, so NWC rises and free cash flow falls, even though revenue and net income may not change.

---

## 5. WACC and CAPM

**WACC = E/(D+E) × Ke + D/(D+E) × Kd × (1 − t)**

| Input | Meaning | This model |
|---|---|---|
| **Ke** (cost of equity) | Return equity investors require | CAPM: **Rf + β × ERP** |
| **Rf** | Risk-free rate | 10-year US Treasury yield (`^TNX`), chosen to match a long-dated cash flow stream |
| **β** (beta) | Sensitivity of the stock to the market | Regression of 5 years of monthly returns against the S&P 500 |
| **ERP** | Extra return investors expect from equities over Treasuries | 5.5% input (typical range 4.5%-6%) |
| **Kd** | Pre-tax cost of debt | Interest expense / debt, or Rf + 100bp if that's unavailable |
| **(1 − t)** | Interest is tax-deductible | 21% marginal US federal rate |
| **Weights** | **Market** values, not book values | Market cap vs. debt (book debt is a standard stand-in for its market value) |

**Apple:** Ke = 4.88% + 1.08 × 5.5% = 10.8%. Kd after tax = 4.6%. Weights 98.4% / 1.6%, so **WACC = 10.7%**.

**Levering and unlevering beta (Hamada).** For a private company, or to use peer betas, you unlever each peer's beta, take the median, and relever it at the target's capital structure:

```
βu = βL / (1 + (1 − t) × D/E)        βL = βu × (1 + (1 − t) × D/E)
```

Unlevered (asset) beta measures business risk only. Levered beta adds financial risk.

> **Q: Why is the cost of equity higher than the cost of debt?**
> Equity holders are paid last in bankruptcy and have no contractual payments, so they bear more risk. Interest is also tax-deductible, which lowers the effective cost of debt further.

> **Q: If a company adds debt, does WACC go down?**
> At first, yes, because cheaper after-tax debt replaces expensive equity. But more leverage raises the cost of equity (levered beta goes up) and eventually the cost of debt (higher default risk). Past the optimal capital structure, WACC rises again.

> **Q: Why not just use the S&P 500's long-run return as the discount rate?**
> Because risk differs from company to company. Beta scales the market premium up or down for the company's own systematic risk.

---

## 6. Discounting and the mid-year convention

Discount factor = 1 / (1 + WACC)^t.

Under the **mid-year convention**, t = 0.5, 1.5, 2.5, … instead of 1, 2, 3. Cash comes in throughout the year, not on 31 December, so discounting it as if it all arrives at year-end understates value. The mid-year convention raises value a little. It's a toggle on the Assumptions tab (`1` = on).

The terminal value here is discounted at the **full** year N. That's standard for the exit-multiple method, because you "sell" at the end of year N. Some banks discount the perpetuity-method TV at N − 0.5 for consistency with the mid-year convention. It's worth knowing that this difference exists.

---

## 7. Terminal value

Usually **60-80% of enterprise value** comes from the terminal value. The model shows this ("PV of TV as % of EV"): 67% and 80% for Apple.

**Perpetuity growth (Gordon growth):**
```
TV = FCF(N) × (1 + g) / (WACC − g)
```
* g must be **below WACC**, or the formula fails. The model returns #N/A, and the sensitivity grid shows "NM".
* g should be at or below long-run nominal GDP growth (about 2-3%). Nothing grows faster than the economy forever.

**Exit multiple:**
```
TV = EBITDA(N) × EV/EBITDA multiple
```
* The multiple comes from comps (here, the peer median, linked live to the Comps tab).
* It's market-based, so it brings today's market sentiment into a supposedly intrinsic valuation.

**Cross-checks** (row 53 of the DCF tab). Always back out the *other* method's implied assumption:
* Implied exit multiple from the perpetuity TV = TV / EBITDA(N). Apple: 9.5x.
* Implied perpetuity growth from the exit TV: g = (TV × WACC − FCF) / (TV + FCF). Apple: 6.2%.

If one implied number is unreasonable (6.2% growth forever is), that method's assumption is aggressive.

> **Q: Which terminal value method do you prefer?**
> Use both and cross-check them. Perpetuity growth is grounded in fundamentals but very sensitive to g and WACC. The exit multiple reflects what buyers actually pay, but it imports current market valuations, which may be inflated or depressed. Bankers often lead with the exit multiple, and academics prefer perpetuity growth.

---

## 8. From enterprise value to share price

```
Enterprise value
– Debt (and other debt-like claims: preferred stock, minority interest, under IFRS 16 leases, unfunded pensions)
+ Cash and short-term investments (and other non-operating assets, e.g. equity investments)
= Equity value
÷ Diluted shares outstanding
= Implied share price
```

* **Enterprise value** is the value of the operating business to *all* capital providers, independent of capital structure. You can think of it as the price to buy the whole company, taking on its debt and keeping its cash.
* **Diluted shares** include in-the-money options, RSUs and convertibles. The proper method is the **treasury stock method**: assume options are exercised, and the exercise proceeds buy back shares at the current price. This tool approximates dilution with the reported diluted/basic share ratio.
* **Minority interest** is *added* to EV (subtracted in the bridge). If a company owns 80% of a subsidiary, it consolidates 100% of the subsidiary's EBITDA, so EV must include the 20% it doesn't own for EV/EBITDA to be consistent.

> **Q: Can enterprise value be negative? Equity value?**
> EV can be negative, if cash exceeds market cap plus debt (some deeply out-of-favour net-cash companies). Equity value can't be negative for a listed stock, because the share price can't go below zero.

> **Q: Why add cash when calculating equity value from EV?**
> A buyer of the whole company gets its cash, which offsets part of the price. Cash is also non-operating: UFCF doesn't include interest income on it, so it has to be added back separately.

---

## 9. Sensitivity tables

The DCF is a point estimate built on very uncertain inputs. The two grids show how the implied price changes with **WACC** (rows) and **terminal growth or exit multiple** (columns). Bankers present valuation as a *range*, and the Summary tab uses each grid's minimum and maximum as the low and high ends.

A common interview point is that WACC and terminal growth have the biggest effect on the result. In Apple's grid, the price moves from $104 to $159 across ±1% WACC and ±1% growth.

The tool writes each grid cell as a closed-form formula, `SUMPRODUCT(FCF / (1+WACC)^period) + TV / (1+WACC)^N`, then the bridge to equity value. Excel's What-If **Data Tables** can't be created reliably from Python and slow workbooks down.

---

## 10. Trading comparables

**Steps:** pick peers → collect financials and share prices → calculate multiples → take the median and quartiles → apply them to the target.

* **Peer selection:** similar business model, growth, margins, size and geography. Apple's peers here are mega-cap tech, not consumer hardware, which is a debatable choice you should be ready to defend.
* **Match numerator and denominator:**
  * **EV** multiples pair with metrics *before* interest, which go to all capital providers: EV/Revenue, EV/EBITDA, EV/EBIT.
  * **Equity value** multiples pair with metrics *after* interest, which go to equity only: P/E (= price / EPS = market cap / net income), P/B.
  * EV/Net income or Price/EBITDA is a mismatch, and interviewers will catch it.
* **Use the median, not the mean,** because one outlier (a hyper-growth name or a depressed one) distorts the mean.
* **LTM vs. NTM:** LTM (last twelve months) is actual data. NTM (next twelve months) uses analyst forecasts and is usually what drives trading. Companies with different fiscal year-ends must be **calendarised** to the same period. This tool uses each company's latest fiscal year, a simplification noted in the README.
* **"NM" (not meaningful):** multiples on negative EBITDA or earnings are excluded. The model returns the text "NM", which MEDIAN and QUARTILE ignore automatically.

**Apple:** the peer median is 17.9x EV/EBITDA, which implies $209/share. Apple trades at 28.9x. That **premium to its peers** is a talking point in itself: quality, its buyback programme, and how predictable its ecosystem is.

> **Q: Why might a DCF give a different value from comps?**
> Comps reflect current market sentiment, including any sector-wide over- or under-valuation. A DCF reflects your own long-term assumptions. The DCF is also very sensitive to WACC and terminal value, and comps can be distorted by poor peer selection or by differences in growth and margins.

> **Q: Rank DCF, comps and precedent transactions by typical value.**
> Precedent transactions are usually highest because they include a **control premium** (typically 20-40%). The DCF varies the most, since it depends entirely on the assumptions. Trading comps sit at the market's current minority-stake valuation.

---

## 11. Rapid-fire checklist

* **Why use FCF instead of net income?** Net income includes non-cash items and leaves out capex and working capital. Value comes from cash.
* **What's the effect of a higher growth rate on a company with negative NWC?** It's positive for FCF, because growth releases cash (Apple).
* **Does a 1% higher WACC or a 1% lower terminal growth rate hurt value more?** Usually WACC, because it hits every year's discount factor as well as the TV denominator. Check it on the Sensitivity tab.
* **Where does stock-based compensation go?** It's non-cash, so it's often added back to FCF. But it's a real cost to shareholders. If you add it back, you must also count the future dilution in the share count. Otherwise, treat it as a cash expense.
* **What discount rate do you use for levered FCF?** The cost of equity.
* **Why use market weights in WACC?** Investors require returns on what they could sell their stake for today, not on historical book values.
* **What does beta > 1 mean?** The stock tends to move more than the market. Apple's raw beta here is 1.08.
* **Why can't the perpetuity growth rate exceed WACC?** The formula breaks (negative or infinite value), and in economic terms the company would eventually become larger than the entire economy.

---

## 12. What this model simplifies (good to say out loud)

1. Fiscal-year comps instead of calendarised LTM or NTM.
2. Leases, minority interest, preferred stock and equity investments are left out of the bridge.
3. Dilution uses a ratio rather than the treasury stock method from the options table.
4. The raw regression beta isn't adjusted. Bloomberg's "adjusted beta" = 0.67 × raw + 0.33 × 1.0.
5. Projection drivers are mechanical historical averages. A real model would build revenue bottom-up (units × price, or by segment) and check it against consensus.

Saying where a model is weak is an easy way to show judgment in an interview.
