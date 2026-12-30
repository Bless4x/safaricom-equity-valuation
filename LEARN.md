# Learning equity valuation with Safaricom

This guide explains every step of the model in this repository for someone who has never valued a
company before. It uses Safaricom's own numbers throughout. Amounts are in KES millions (KES m) or
KES billions (KES bn) unless stated; Safaricom's financial year ends on 31 March, so "FY2026" means
the year to 31 March 2026 and "H1 FY2027" means the six months to 30 September 2026.

By the end you should be able to rebuild the target price on paper and defend it in an interview.

---

## 1. What we are trying to answer

A share is a claim on a company's future cash. Valuation asks: *if I add up all the cash this
business will generate for its owners, and allow for the fact that future cash is worth less than
cash today and is uncertain, what is one share worth?* If that number (the **target price** or
**fair value**) is well above the market price, the share looks cheap; well below, it looks
expensive.

Our answer for Safaricom is **KES 32.33 a share**, against a market price of **KES 33.55** on 29
December 2026: 3.6% below the market, which under our rule (Buy above +15%, Sell below -10%) is a
**Hold**. The rest of this guide shows where that number comes from and how fragile it is.

---

## 2. Reading the three financial statements (FY2026)

Every valuation starts with the published accounts. There are three statements, and they connect.

### 2.1 The income statement: did the business make a profit this year?

| FY2026, KES m | |
|---|---:|
| Total revenue | 427,559.1 |
| of which M-PESA revenue | 182,741.9 |
| Direct costs, credit losses and other operating costs | (207,297.1) |
| **EBITDA** | **220,262.0** |
| Depreciation and amortisation (D&A) | (73,940.1) |
| **EBIT (operating profit)** | **146,321.9** |
| Net finance cost and other items | (19,504.0) |
| Profit before tax | 126,817.9 |
| Income tax | (53,141.9) |
| **Profit after tax** | **73,676.0** |
| Loss attributable to non-controlling interests | 21,932.6 |
| **Profit attributable to Safaricom's owners** | **95,608.6** |
| Basic earnings per share (EPS) | KES 2.39 |

Things to notice:

- **EBITDA** (earnings before interest, tax, depreciation and amortisation) is a rough measure of the
  cash the operations throw off before reinvestment. Safaricom's EBITDA margin was 51.5%: more than
  half of every shilling of revenue.
- **D&A** is the accounting cost of using up masts, network equipment and licences bought in earlier
  years. It is not a cash payment this year; the cash went out when the equipment was bought.
- **EBIT = EBITDA - D&A.** Check it: 220,262.0 - 73,940.1 = 146,321.9. Our tests check this identity
  for every year.
- **Tax looks high**: 53,141.9 / 126,817.9 = 41.9%. Kenya's corporate rate is 30%, but Ethiopia's
  losses cannot be offset against Kenyan profits, so the group pays Kenyan tax on Kenyan profit while
  Ethiopia's losses give no tax relief.
- **Profit to owners is bigger than profit after tax.** That looks odd until you know that Safaricom
  owns only part of Safaricom Telecommunications Ethiopia. The other shareholders (Vodacom, Sumitomo,
  British International Investment and IFC) carry their share of the Ethiopian loss, so 21,932.6 of
  the loss is "given back" to them. EPS uses the owners' figure: 95,608.6 / 40,065.4m shares = KES 2.39.

### 2.2 The balance sheet: what does the company own and owe at a point in time?

At 31 March 2026 (KES m):

| Assets | | Liabilities and equity | |
|---|---:|---|---:|
| Property, plant & equipment | 248,886.8 | Borrowings | 109,255.0 |
| Intangible assets (licences, software) | 108,165.0 | Lease liabilities | 57,510.5 |
| Right-of-use assets (leased sites) | 38,370.1 | Trade and other payables | 94,833.7 |
| Receivables | 39,416.9 | Other liabilities | 25,525.1 |
| Cash | 26,955.3 | Equity attributable to owners | 201,134.8 |
| Other assets | 56,251.3 | Non-controlling interests | 29,786.3 |
| **Total assets** | **518,045.4** | **Total liabilities + equity** | **518,045.4** |

The balance sheet must balance: total liabilities 287,124.3 + total equity 230,921.1 = 518,045.4.

Two ideas matter for valuation:

- **Net debt** = borrowings - cash. Excluding leases: 109,255.0 - 26,955.3 = 82,299.7. Including the
  lease liabilities (which are really long-term rent contracts for tower sites and shops, and behave
  like debt) it is 139,810.2. We treat leases as debt; Section 9 explains why that choice must be
  consistent with how cash flows are measured.
- **Non-controlling interests (NCI)** of 29,786.3 are the part of the group's equity that belongs to
  the minority partners in Ethiopia, not to Safaricom's shareholders.

### 2.3 The cash flow statement: where did the cash actually go?

FY2026 (KES m):

| | |
|---|---:|
| Net cash from operating activities | 169,907.8 |
| Capital expenditure (PPE + intangibles) | (91,824.4) |
| Lease payments (principal + interest) | (10,529.8) |
| Dividends paid | (60,555.0) |

Operating cash flow (169.9bn) is lower than EBITDA (220.3bn) mainly because of tax paid and working
capital. Cash conversion (operating cash flow / EBITDA) was 77%.

**Two capex measures.** The cash flow statement shows 91.8bn of cash capex, but Safaricom's own
reported capex (what management guides on) was 74.5bn for the group: 55.8bn in Kenya and 18.7bn in
Ethiopia. Management's figure is an accrual measure (assets added in the year, excluding IAS 29
adjustments); the cash figure is what was paid in the year, including payments for earlier additions. Our forecast uses management's measure because that is what guidance is given
in; this is noted in `data/financials.json`.

### 2.4 Segments: two very different businesses

| FY2026, KES m | Kenya | Ethiopia |
|---|---:|---:|
| Revenue | 412,089.0 | 17,355.7 |
| EBITDA | 233,885.7 | (15,352.6) |
| EBIT | 182,303.9 | (37,710.7) |
| Capex | 55,785.2 | 18,731.0 |

Kenya is a mature, very profitable business (44.2% EBIT margin). Ethiopia launched in 2022 and is
still losing money while it builds a network. That contrast is the reason we value them separately
(Section 10).

---

## 3. Ratios: turning statements into a story

Ratios let you compare years and companies. From `scomval/history.py` (group figures unless noted):

| | FY2022 | FY2024 | FY2026 |
|---|---:|---:|---:|
| Revenue growth | - | 12.4% | 10.0% |
| EBITDA margin | 50.0% | 46.7% | 51.5% |
| EBIT margin | 36.6% | 23.0% | 34.2% |
| Kenya EBIT margin | 38.3% | 40.9% | 44.2% |
| M-PESA share of service revenue | 38.3% | 41.7% | 44.1% |
| Return on equity (ROE) | 49.9% | 27.8% | 47.5% |
| Return on invested capital (ROIC) | 32.6% | 11.8% | 27.6% |
| Net debt incl. leases / EBITDA | 0.37x | 0.86x | 0.63x |
| Payout ratio (DPS / EPS) | 79.9% | 76.4% | 83.7% |

How to read them:

- **Margins** show pricing power and cost control. Group margins fell in FY2023-FY2024 because
  Ethiopia's start-up losses were consolidated; Kenya's own EBIT margin rose from 38.3% to 44.2%.
- **M-PESA's share** rising from 38% to 44% tells you the growth engine is mobile money, not voice.
- **ROE** (profit to owners / owners' equity) is very high because Safaricom pays out most of its
  profit, keeping equity small. ROIC (EBIT x (1 - 30%) / invested capital, where invested capital = total equity + borrowings + lease
  liabilities - cash) is the better test of
  whether the business earns more than its cost of capital: 27.6% against a 16.5% WACC means Kenya
  creates value.
- **Net debt/EBITDA** of 0.63x is low leverage; banks typically worry above 2-3x.
- **Payout** above 80% with dividend cover of 1.2x means little profit is retained. That matters for
  the dividend model in Section 12.

Definitions for every ratio are in the docstring of `scomval/history.py`.

---

## 4. What a DCF is, step by step

A **discounted cash flow (DCF)** valuation says a business is worth the present value of the cash it
will generate. The steps:

1. **Forecast** revenue, costs, investment and therefore free cash flow for a few years (we use
   five: FY2027 to FY2031).
2. **Discount** each year's cash flow back to today at a rate that reflects risk (the WACC).
3. Add a **terminal value** for all the years after the forecast.
4. The total is the **enterprise value (EV)**: the value of the operating business to all
   providers of capital, lenders and shareholders together.
5. Walk from EV to **equity value** by subtracting what belongs to others (net debt, minority
   interests) and adding assets not in the cash flows (associates).
6. Divide by the number of shares.

Why discount? KES 100 in a year is worth less than KES 100 today, because you could invest today's
money (at 12.5% in a Kenyan 10-year government bond) and because the future amount is uncertain.
The present value of a cash flow C received in t years at rate r is C / (1 + r)^t.

---

## 5. Free cash flow to the firm (FCFF)

FCFF is the cash the operating business generates after tax and reinvestment, before paying lenders
or shareholders:

**FCFF = EBIT x (1 - tax rate) + D&A - capex - new leases - increase in working capital**

- *EBIT x (1 - tax)* is NOPAT, operating profit after the tax the business would pay with no debt.
  Interest is left out on purpose: the cost of debt is in the discount rate instead, so counting
  interest here as well would double count it.
- *+ D&A* because it was a non-cash cost.
- *- capex* because the network must be maintained and expanded.
- *- new leases* because we treat leases as debt. When Safaricom signs a new tower lease it is
  effectively borrowing to buy the use of that site, so the new lease is an investment, like capex.
  Lease payments are then a debt service item and stay out of FCFF.
- *- working capital*: we hold it flat, which is a simplification (Section 14 lists it as a weakness).

Kenya FY2027E, our base case (KES bn):

| | FY2027E |
|---|---:|
| Revenue (+10.5%) | 455.4 |
| EBIT (43.7% margin) | 199.0 |
| Tax at 30% | (59.7) |
| NOPAT | 139.3 |
| + D&A (12.5% of revenue) | 56.9 |
| - Capex (guidance mid-point) | (59.5) |
| - New leases (2% of revenue) | (9.1) |
| **FCFF** | **127.6** |

Where the assumptions come from (the full register with reasons is in `scomval/assumptions.py`, the
workbook's *Assumptions* sheet and the demo):

- **Revenue growth 10.5%** in FY2027: Kenya revenue grew 12.5% in H1 FY2027 and 8.1% in FY2026. Growth
  then fades by a point a year to 6.5% in FY2031, approaching long-run nominal GDP growth.
- **EBIT margin 43.7%** in FY2027 gives Kenya EBIT of KES 199.0bn, the top of management's KES
  195-199bn guidance. From FY2028 the margin is held at 44.0%, flat on FY2026's 44.2%.
- **Capex** of KES 59.5bn in FY2027 is consistent with the group guidance of KES 64-70bn once Ethiopia
  is included; after that 13.5% of revenue, the FY2022-FY2026 Kenya average.

**Timing.** Our valuation date is 31 December 2026 and the latest balance sheet is 30 September 2026.
The first half of FY2027 has already happened, and its cash is already reflected in the 30 September
net debt. So only the second half counts: FCFF for H2 FY2027 = full-year forecast (127.6) less the
actual first-half FCFF (58.7) = 68.9bn. Counting the whole year would count six months of cash twice.

---

## 6. WACC and CAPM: the discount rate

The **weighted average cost of capital (WACC)** is the return lenders and shareholders together
require. It is a weighted average of the cost of equity and the after-tax cost of debt:

**WACC = E/(D+E) x Ke + D/(D+E) x Kd x (1 - tax)**

### Cost of equity with CAPM

The **Capital Asset Pricing Model** says investors require the risk-free rate plus a premium for the
risk they cannot diversify away:

**Ke = risk-free rate + beta x equity risk premium**

- **Risk-free rate.** For a valuation in Kenyan shillings, use a shilling rate: the 10-year Kenyan
  government bond yield, 12.50%. But see Section 7: this is not truly risk-free.
- **Beta** measures how much the share moves with the market. 1.0 = moves with the market; 0.86 =
  a little less. Our 0.86 is a Bloomberg adjusted beta (1-year weekly returns against the NSE 20),
  published by Rock Investment Bank in July 2026. It is a single estimate, which is a weakness.
- **Equity risk premium (ERP).** The extra return investors demand for holding shares rather than
  government bonds. Aswath Damodaran (NYU) estimates a mature-market ERP of 4.23% and an additional
  country risk premium (CRP) for Kenya of 9.71%.

### Cost of debt

Safaricom's 2025 green bond pays 10.40%. Interest is tax-deductible, so the after-tax cost is
10.40% x (1 - 30%) = 7.28%.

### Weights

Use market values, not book values: equity = 33.55 x 40,065.4m shares = KES 1,344.2bn; debt =
borrowings 139.1bn + leases and licence payables 94.8bn = 233.9bn (30 September 2026). So equity is
85.2% and debt 14.8%.

### Putting it together (base case)

Ke = (12.50% - 6.37%) + 0.86 x (4.23% + 9.71%) = 6.13% + 11.99% = **18.12%**

WACC = 85.2% x 18.12% + 14.8% x 7.28% = **16.51%**

---

## 7. The Kenya country-risk question

This is the most important judgement in the whole model, and a favourite interview topic.

A Kenyan shilling government bond yields 12.50%. That yield already contains two things: expected
shilling inflation, and compensation for the chance that the Kenyan government defaults. Damodaran's
Kenya country risk premium (9.71%) is also built from Kenya's default risk (a default spread of 6.37%,
scaled up because equities are riskier than bonds).

If you take the 12.50% yield *and* add 0.86 x (4.23% + 9.71%), you have charged for Kenya's default
risk twice. That "full stack" gives a cost of equity of 24.5%, a WACC of 21.9% and a target price of
only KES 20.98. We show it but do not use it.

Damodaran's own fix is to strip the default spread out of the local yield to get a shilling
risk-free rate (12.50% - 6.37% = 6.13%), then add the full country premium through the ERP. That is
our base case. The alternatives:

| Treatment | Ke | WACC | Target |
|---|---:|---:|---:|
| KES yield + beta x mature ERP (no extra country premium) | 16.14% | 14.83% | 38.73 |
| **Base: (KES yield - default spread) + beta x (mature ERP + Kenya CRP)** | **18.12%** | **16.51%** | **32.33** |
| KES yield + beta x (mature ERP + CRP net of default spread) | 19.01% | 17.27% | 30.08 |
| USD build converted to KES (inflation differential) | 18.25% | 16.62% | 31.98 |
| Full stack (double counts, not used) | 24.49% | 21.94% | 20.98 |
| Rock Investment Bank's published WACC (context) | - | 19.44% | 25.06 |

The defensible treatments cluster around KES 30-39. Notice how much the answer moves with the
discount rate: that is why we report a range, not just a point.

---

## 8. Terminal value

We cannot forecast every year forever, so after FY2031 we assume FCFF grows at a constant rate g for
ever. The value of a growing perpetuity, at the end of FY2031, is the **Gordon growth formula**:

**TV = FCFF(FY2031) x (1 + g) / (WACC - g)**

- **g = 6.0%**: the IMF expects Kenyan inflation of about 5% in the long run; add 1% real growth for
  a mature telecom. A nominal shilling growth rate, to match the shilling cash flows and shilling WACC.
- The formula only works if WACC > g. If g approached WACC the value would explode to infinity; our
  code refuses to run if WACC <= g, and the tests check that guard.

Numbers: TV = 172.2 x 1.06 / (16.51% - 6.0%) = KES 1,736.3bn at 31 March 2031. Discounted 4.25 years
back to 31 December 2026 it is worth KES 906.9bn, **64% of the enterprise value**. That share is
normal for a DCF and is the reason the WACC and g assumptions matter so much.

**Sanity check:** the terminal value is 4.96x FY2031 EBITDA. The four African peers trade at 5.02x to
7.05x trailing EBITDA today, so our terminal value is not aggressive.

### The Kenya enterprise value

| KES bn | H2 FY27 | FY28 | FY29 | FY30 | FY31 | TV |
|---|---:|---:|---:|---:|---:|---:|
| FCFF | 68.9 | 138.6 | 150.4 | 161.7 | 172.2 | 1,736.3 |
| Years from 31 Dec 2026 | 0.00 | 0.75 | 1.75 | 2.75 | 3.75 | 4.25 |
| Present value | 68.9 | 123.6 | 115.1 | 106.2 | 97.1 | 906.9 |

Sum: 510.9 + 906.9 = **KES 1,417.8bn**. Cash flows are assumed to arrive mid-year (the "mid-period
convention"), which is why FY2028 is discounted 0.75 years rather than 1.25. The H2 FY2027 flow is
treated as arriving at the valuation date.

Notice that the terminal value is discounted 4.25 years (from 31 March 2031, the end of FY2031), not
3.75. The Gordon formula values flows that arrive one year apart starting a year after the date it
is measured at, so this treats FY2032 onwards as end-of-year cash. If you assume those later flows
also arrive mid-year, as the explicit years do, you would discount the terminal value 3.75 years
instead, which adds about KES 1.8 a share. Both conventions are used in practice; ours is the more
conservative one. Be ready to say which you used and why.

---

## 9. The equity bridge

Enterprise value belongs to everyone who funds the business. To get to shareholders:

| | KES bn |
|---|---:|
| Kenya enterprise value | 1,417.8 |
| less Kenya net debt (borrowings + leases + licence payable - cash) | (129.9) |
| plus Safaricom's share of Ethiopia equity | 0.0 |
| plus associates and joint ventures (book value) | 7.5 |
| **Equity value** | **1,295.4** |
| / shares in issue (bn) | 40.07 |
| **Target price, KES** | **32.33** |

The **consistency rule**: because new leases were deducted in FCFF as if they were investment, lease
liabilities must be deducted here as debt and included in the WACC's debt weight. If instead you
treated lease payments as an operating cost (lowering FCFF), you would *not* deduct lease liabilities.
Doing both, or neither, is the classic bridge mistake. The same logic applies to the roughly KES 27bn
licence fee payable for the renewed 25-year spectrum licence (recognised from 1 July 2026): it is a deferred payment for an asset,
so it sits in net debt.

---

## 10. Sum of the parts (SOTP) and non-controlling interests

A **sum-of-the-parts** valuation values each division separately and adds them up. It is the right
tool when the divisions have different risk and growth: Kenya is mature and cash-generative;
Ethiopia is a start-up in a riskier economy.

**Ethiopia** is valued with scenarios rather than a single DCF, because its future is genuinely
uncertain:

- Revenue grows fast (base: 40% in FY2027 falling to 20%, anchored to the 74% H1 FY2027 growth and
  fading with IMF nominal GDP); EBITDA margin rises from 5% to 33% as the network fills up
  (management targets EBITDA break-even).
- Value = the cash flows (EBITDA less capex, no tax because of accumulated losses) plus an exit value
  at FY2031 of 5.45x EBITDA (the peer median), discounted at 22.0% (a shilling risk-free rate plus
  beta 1.0 x (mature ERP + Ethiopia's 11.66% country premium)).

Base case: enterprise value KES 53.3bn, but Ethiopia's net debt is KES 63.5bn, so equity would be
negative. Shareholders have **limited liability**: equity cannot be worth less than zero, so we floor
it at zero. (Strictly, Safaricom has guaranteed some vendor financing, which is why the bear case is
discussed as a risk in the note.)

**NCI.** Even when Ethiopia has value, only Safaricom's **54.09%** effective interest belongs to
Safaricom's shareholders. In the bull case Ethiopia's equity is worth about KES 50.6bn, of which
Safaricom's share is KES 27.3bn, or KES 0.68 a share. The other 45.91% is the minority partners'.
Forgetting to strip out minority interests is a common error that overstates value.

| Ethiopia case | Safaricom's share, KES bn | Target price |
|---|---:|---:|
| Zero | 0.0 | 32.33 |
| Bear | 0.0 | 32.33 |
| Base | 0.0 | 32.33 |
| Bull | 27.3 | 33.01 |

That is why we call Ethiopia "a free option": the share price does not need it to work, but it
could add value if it succeeds.

---

## 11. IAS 29 in plain English

IAS 29 is the accounting standard for companies operating in a **hyperinflationary economy** (roughly,
where prices have risen about 100% over three years). Ethiopia was treated as hyperinflationary, so
Safaricom restated its Ethiopian accounts for inflation until 30 June 2025. The effects: assets are
revalued upwards (so depreciation is higher) and a "monetary gain or loss" appears in the income
statement. These are accounting entries, not cash.

Why it matters to us:

- Safaricom's guidance excludes IAS 29, so our forecasts exclude it too. Mixing a forecast "excluding
  IAS 29" with history "including IAS 29" would make margins look like they jumped.
- A DCF uses cash flows, and IAS 29 does not change cash, so the valuation is unaffected.
- Historical figures in this repo are as reported. FY2023-FY2025 include IAS 29 restatement, and
  FY2026 includes its unwinding: KES 7.6bn off group EBIT (EBIT excluding IAS 29 was KES 153.9bn,
  against 146.3bn reported), mostly extra depreciation in Ethiopia. So part of the jump from FY2026
  EBIT to our FY2027 forecast is just the accounting effect dropping out.

---

## 12. Cross-checks

### Trading comparables

**Comparables** value a company by applying the multiples at which similar listed companies trade.

| Peer median (MTN Group, Airtel Africa, MTN Nigeria) | Multiple | Safaricom metric | Implied price |
|---|---:|---:|---:|
| EV/EBITDA x FY2026A EBITDA | 5.45x | KES 220.3bn | 24.68 |
| EV/EBITDA x FY2027E EBITDA | 5.45x | KES 257.1bn | 29.70 |
| Forward P/E x FY2027E EPS | 11.77x | KES 2.98 | 35.11 |
| Trailing P/E x FY2026A EPS (not used) | 19.49x | KES 2.39 | 46.58 |

An EV multiple gives enterprise value, so you still need the bridge: subtract group net debt and
minority interests, add associates, divide by shares. A P/E gives a price directly.

**Why Vodacom is excluded.** Vodacom owns a large stake in Safaricom, so its value partly *is*
Safaricom; using it would be circular. Its trailing P/E (8.5x against 15.0x forward) is also
distorted by a one-off. **Why trailing P/E is excluded.** The peers' trailing earnings were hit by
currency losses in Nigeria and elsewhere, which inflates their P/E.

Comps range: **KES 24.68 - 35.11**. Safaricom itself trades at 7.1x FY2026 EV/EBITDA, a premium to
peers that its margins and M-PESA arguably earn.

### Dividend discount model (DDM)

The DDM values the share as the present value of future dividends, discounted at the cost of
equity (18.12%), with an 80% payout of forecast earnings and 6% growth after FY2031. It gives
**KES 24.89**. It is lower than the DCF mainly because an 80% payout leaves cash inside the business that the
DCF counts but the DDM does not: the DDM only values what is paid out, and its 6% dividend growth
is not linked to what the retained cash earns. Using the cost of equity is not itself a reason for
the gap: dividends belong to shareholders, so the cost of equity is the right rate for them, just as
the WACC is the right rate for FCFF, which belongs to lenders and shareholders together.

### Published analyst targets

Published targets range from KES 38.25 (Rock Investment Bank) to KES 53.00, mean KES 45.21. Rock IB
uses a 19.44% WACC, higher than ours, yet reaches a higher target, so its cash-flow forecasts are
presumably more optimistic than ours. We show targets for context only; they are not evidence of value.

### Football field

The football field chart (`reports/figures/football_field.png`) lines up every method's range
against the share price. Most ranges overlap around KES 25-39 and the price of 33.55 sits inside
them, which supports a Hold.

---

## 13. Sensitivity: how wrong could we be?

WACC x terminal growth (KES per share):

| WACC \ g | 4% | 5% | 6% | 7% | 8% |
|---|---:|---:|---:|---:|---:|
| 14.5% | 34.02 | 36.79 | 40.20 | 44.53 | 50.19 |
| 15.5% | 30.94 | 33.16 | 35.85 | 39.17 | 43.38 |
| **16.5%** | 28.35 | 30.17 | **32.33** | 34.95 | 38.18 |
| 17.5% | 26.16 | 27.66 | 29.43 | 31.53 | 34.07 |
| 18.5% | 24.27 | 25.53 | 26.99 | 28.71 | 30.75 |

One point of WACC moves the price by about KES 3. Within ±1 point on both WACC and g the range is
KES 27.66 - 39.17. The workbook and the demo also have an EBIT margin x WACC table: each point of
Kenya margin is worth about KES 0.85.

---

## 14. How to defend the target price in an interview

A good structure, in under two minutes:

1. **Conclusion first.** "Hold, KES 32.33, about 4% below the price. Kenya is priced about right and
   Ethiopia is a free option."
2. **Method.** "Sum of the parts: a five-year FCFF DCF for Kenya at a 16.5% shilling WACC and 6%
   terminal growth, Ethiopia in three scenarios with equity floored at zero and only our 54% share
   counted."
3. **The key assumption and why.** "FY2027 is anchored to guidance: Kenya EBIT KES 199bn, the top of
   the 195-199bn range. Margins are flat after that. The cost of equity uses Damodaran's local
   currency build to avoid double counting country risk."
4. **Cross-checks.** "Comps give 24.7-35.1, the DDM 24.9, and our FY2027 revenue and EPS are within
   1-2% of consensus."
5. **What would change my mind.** "The discount rate is the debate: if you think the full country
   premium belongs on top of the bond yield the stock is a Sell; if you think the bond yield already
   covers it, it is a marginal Buy at 38.7 (+15.5%). Ethiopia reaching break-even faster is the main upside."

Be ready to admit weaknesses: a single beta estimate, thin segment balance sheets, working capital
held flat, and a terminal value that is 64% of EV.

---

## 15. Twelve interview questions with model answers

**1. Walk me through a DCF.**
Forecast free cash flow to the firm for five years: EBIT after tax, plus D&A, less capex, leases and
working capital investment. Discount each year at the WACC. Add a terminal value, usually a Gordon
growth perpetuity, discounted the same way. That gives enterprise value. Subtract net debt and
minority interests, add non-operating assets such as associates, and divide by shares. For
Safaricom: Kenya EV KES 1,417.8bn, less net debt 129.9bn, plus associates 7.5bn, over 40.07bn shares
gives KES 32.33.

**2. Why FCFF and WACC rather than FCFE and cost of equity?**
FCFF is independent of how the company is financed, so it is cleaner when debt levels change. The
financing is captured in the WACC. With FCFE you must forecast borrowing and repayments, which is
harder. Both should give the same answer if done consistently.

**3. How did you get the cost of equity?**
CAPM: a shilling risk-free rate of 6.13% (the 12.50% ten-year yield less Kenya's 6.37% default
spread), plus beta 0.86 times the mature-market ERP of 4.23% plus Kenya's 9.71% country premium.
That is 18.12%.

**4. Why not just use the 12.5% bond yield as the risk-free rate and add the country premium?**
Because the bond yield already includes compensation for Kenya's default risk, and the country
premium is built from that same default risk. Adding both counts it twice and gives a 24.5% cost of
equity and a KES 21 target. I show that case but don't use it.

**5. How did you choose terminal growth?**
It must be a long-run nominal shilling rate, below the WACC and no faster than the economy for ever.
The IMF expects Kenyan inflation around 5%; I add 1% real growth, giving 6%. The implied exit multiple
of 5.0x EBITDA is below where peers trade, so it is not aggressive.

**6. What share of your value is the terminal value, and is that a problem?**
64%. That is typical for a business with a long life. It means the result is sensitive to WACC and
g, which is why I show a sensitivity table: ±1 point on both gives KES 27.66 - 39.17.

**7. How do you treat leases?**
As debt, consistently. New leases are deducted from FCFF like capex, lease liabilities are deducted in
the bridge and included in the WACC's debt weight. If you treat lease payments as an operating cost
instead, you must not also deduct the lease liability.

**8. Why value Ethiopia separately?**
It has completely different risk and economics: loss-making, in a country with a higher risk premium
and currency risk, and only 54.09% owned. One blended WACC would undervalue Kenya or overvalue
Ethiopia. Separately, I use a 22% discount rate and scenarios, floor equity at zero and take only
Safaricom's share.

**9. What is a non-controlling interest and why does it matter?**
The part of a consolidated subsidiary owned by other shareholders. Safaricom consolidates 100% of
Ethiopia's revenue and costs but owns 54.09%. When you value the whole subsidiary you must remove the
minorities' 45.91%, or you overstate Safaricom's value.

**10. Why exclude Vodacom from the comps?**
Vodacom is a major shareholder of Safaricom, so part of its value is Safaricom's value; using it to
value Safaricom is circular. Its trailing P/E is also distorted by a one-off. I show it for
reference only.

**11. Your target is KES 32 and consensus is KES 45. Who is right?**
Our forecasts are close to consensus (FY2027 revenue KES 479.7bn vs 478.5bn; EPS 2.98 vs 2.94), so the
gap is mainly the discount rate and long-term assumptions. At a 14.8% WACC (no country premium beyond
the bond yield) I get KES 38.7. I would rather be explicit about the discount rate than assume it
away, but I accept the country-risk choice is a judgement.

**12. What are the main risks to your view?**
Ethiopia needing more capital or failing to reach break-even; new taxes and regulation in Kenya
(excise duty, mobile termination rates, pressure to separate M-PESA); competition in mobile money
from Airtel Money and banks; a weaker shilling raising the cost of imported equipment; and
spectrum or licence costs above what our capex allows. On the upside, falling Kenyan interest rates
would lower the WACC, and each point is worth about KES 3 a share.

---

## 16. Common beginner mistakes (and how this model avoids them)

1. **Mixing currencies.** Shilling cash flows must be discounted at a shilling rate, and the
   terminal growth must be a shilling growth rate. Using a US dollar WACC on shilling cash flows makes
   Safaricom look more valuable than it is, because shilling cash flows include Kenyan inflation of
   about 5% a year, roughly 2-3 points more than the US inflation built into a dollar rate. Every rate here is in shillings; the "USD build"
   alternative converts its dollar cost of equity into shillings before using it.
2. **Double counting.** Interest in FCFF and in the WACC; lease payments in FCFF and lease
   liabilities in net debt; the H1 FY2027 cash flow in the forecast and in the 30 September net debt;
   Kenya's default risk in the bond yield and in the country premium. Each is handled once.
3. **Using the wrong net debt.** Kenya's DCF is matched with Kenya's net debt (KES 129.9bn, from the
   H1 FY2027 investor presentation), not the group figure (KES 193.4bn), because Ethiopia's debt is
   dealt with inside the Ethiopia valuation.
4. **Forgetting minorities.** Ethiopia's value is multiplied by 54.09% before it is added.
5. **Letting the terminal value run away.** g is capped well below WACC, checked against an implied
   exit multiple (5.0x EBITDA, below peers), and its share of EV (64%) is reported.
6. **Comparing apples with pears in comps.** EV multiples go with EBITDA and a bridge to equity;
   P/E multiples go with EPS and need no bridge. Distorted multiples (trailing peer P/E, Vodacom) are
   shown but excluded, with the reason written down.
7. **False precision.** A target to two decimals is a calculation, not a forecast. Always give the
   range and the main sensitivity alongside it.
8. **Hard-coding numbers in Excel.** Every calculated cell in the workbook is a formula linked to the
   blue inputs, so an assumption change flows through; the build checks Excel's own recalculation
   against Python on 851 cells.

---

## 17. Where to look in the repository

- `scomval/assumptions.py`: every forecast input and the reason for it.
- `scomval/model.py`: the WACC, DCF, Ethiopia scenarios, bridge, comps and DDM.
- `models/Safaricom_Valuation_Model.xlsx`: the same model in Excel with live formulas. Change a blue
  cell on *Assumptions* (for example the cost-of-equity method selector or the Ethiopia scenario) and
  watch the *Cover* sheet's target price move.
- `reports/Safaricom_Equity_Research_Note.pdf`: the four-page note.
- `tests/test_valuation.py`: the checks, each one a small lesson in what can go wrong.
- https://blessedmasai-safaricom-valuation.vercel.app: the interactive version.

*Independent student project by Blessed Masai. Not investment advice.*
