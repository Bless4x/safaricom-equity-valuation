"""Every input the valuation uses, in one place.

Two kinds of number live here:

* sourced inputs, read from data/*.json (prices, yields, balance-sheet items);
* forecast / judgement assumptions, typed here, each with the reasoning that
  anchors it (FY2027 guidance, the H1 FY2027 run-rate, or history).

`base_inputs()` returns a plain dict that every other module reads.
`ASSUMPTION_TABLE` is the human-readable table used in the Excel model, the
research note and the README.
"""
from __future__ import annotations

import copy

from . import data

FORECAST_YEARS = ["FY2027", "FY2028", "FY2029", "FY2030", "FY2031"]

# ---------------------------------------------------------------------------
# Forecast assumptions (judgement). Reasoning is in ASSUMPTION_TABLE below.
# ---------------------------------------------------------------------------
KENYA = {
    "rev_growth": [0.105, 0.095, 0.085, 0.075, 0.065],
    "ebit_margin": [0.437, 0.440, 0.440, 0.440, 0.440],
    "da_pct": 0.125,
    "capex_fy27": 59500.0,
    "capex_pct": [None, 0.135, 0.135, 0.135, 0.135],
    "lease_pct": 0.020,
    "nwc_pct": 0.0,
}

ETHIOPIA_SCENARIOS = {
    "bear": {
        "rev_growth": [0.30, 0.25, 0.20, 0.15, 0.12],
        "ebitda_margin": [0.00, 0.08, 0.14, 0.18, 0.22],
        "capex_fy27": 9000.0,
        "capex_pct": [None, 0.28, 0.25, 0.22, 0.20],
        "multiple_rule": "min",      # lowest peer EV/EBITDA excl. Vodacom
    },
    "base": {
        "rev_growth": [0.40, 0.35, 0.30, 0.25, 0.20],
        "ebitda_margin": [0.05, 0.15, 0.23, 0.29, 0.33],
        "capex_fy27": 7500.0,
        "capex_pct": [None, 0.25, 0.22, 0.20, 0.18],
        "multiple_rule": "median",   # median peer EV/EBITDA excl. Vodacom
    },
    "bull": {
        "rev_growth": [0.45, 0.40, 0.35, 0.30, 0.25],
        "ebitda_margin": [0.08, 0.20, 0.30, 0.36, 0.40],
        "capex_fy27": 6000.0,
        "capex_pct": [None, 0.22, 0.19, 0.17, 0.15],
        "multiple_rule": "max_all",  # highest peer multiple incl. Vodacom
    },
}

VALUATION = {
    "valuation_date": "2026-12-31",
    "balance_sheet_date": "2026-09-30",
    "first_period_mid": 0.0,       # mid-point of H2 FY2027 (Oct-Mar) = 31 Dec 2026
    "terminal_growth": 0.06,
    "ke_method": "damodaran",
    "kd_pre_tax": 0.104,
    "eth_beta": 1.0,
    "eth_active": "base",
    "eth_da": 15000.0,
    "payout": 0.80,
    "ddm_first_period": 0.5,
    "buy_above": 0.15,
    "sell_below": -0.10,
}


def _pct(x: float) -> float:
    return x / 100.0


def base_inputs() -> dict:
    """All inputs as one dict (KES m; rates as decimals)."""
    fin = data.financials()
    mkt = data.market()
    sup = data.supplementary()
    nd = sup["net_debt_30-Sep-2026"]

    kenya_nd = nd["kenya_net_debt_bn"]["value"] * 1000.0
    group_nd = nd["group_net_debt"]["value"]

    h1 = data.year(data.H1)
    kfin = sup["kenya_h1fy27"]["net_finance_cost"]["value"]
    group_nf_h1 = h1["income_statement"]["net_finance_cost"]

    inp = {
        # market
        "share_price": mkt["share_price"]["latest_close"]["value"],
        "price_date": mkt["share_price"]["latest_close"]["date"],
        "shares_m": data.item("FY2026", "other", "shares_in_issue") / 1e6,
        "week52_low": mkt["share_price"]["week52_low"]["value"],
        "week52_high": mkt["share_price"]["week52_high"]["value"],
        # WACC inputs
        "rf": _pct(mkt["risk_free"]["kenya_10y_govt_bond_yield_pct"]["value"]),
        "kenya_default_spread": _pct(mkt["erp"]["kenya"]["adj_default_spread_pct"]),
        "kenya_crp": _pct(mkt["erp"]["kenya"]["country_risk_premium_pct"]),
        "ethiopia_crp": _pct(mkt["erp"]["ethiopia"]["country_risk_premium_pct"]),
        "mature_erp": _pct(mkt["erp"]["mature_market_erp_pct"]["value"]),
        "beta": mkt["beta"]["published_estimates"][0]["value"],
        "usd_sovereign_yield": _pct(mkt["risk_free"]["kenya_usd_eurobond_yields_pct_2026_12_23"]["2036"]),
        "tax_rate": _pct(mkt["tax_rates"]["kenya_corporate_pct"]["value"]),
        "gross_debt": nd["group_borrowings_total"]["value"] + nd["group_lease_liabilities_and_licence_payables"]["value"],
        "rock_wacc": 0.1944,
        "rock_ke": _pct(mkt["analyst_targets"][0]["wacc_inputs"]["avg_cost_of_equity_pct"]),
        # balance sheet / bridge (30 Sep 2026)
        "group_net_debt": group_nd,
        "kenya_net_debt": kenya_nd,
        "ethiopia_net_debt": group_nd - kenya_nd,
        "associates": h1["balance_sheet"]["investments_in_associates_jv"],
        "nci_book": h1["balance_sheet"]["non_controlling_interests"],
        "eth_ownership": _pct(sup["ethiopia_ownership"]["safaricom_effective_interest_pct"]["30-Sep-2026"]),
        # Kenya base year and H1 FY2027 actuals
        "kenya_rev_fy26": data.segment("FY2026", "kenya", "total_revenue"),
        "kenya_h1": {
            "revenue": data.segment(data.H1, "kenya", "total_revenue"),
            "ebitda": data.segment(data.H1, "kenya", "ebitda"),
            "ebit": data.segment(data.H1, "kenya", "ebit"),
            "capex": data.segment(data.H1, "kenya", "capex"),
        },
        "eth_rev_fy26": data.segment("FY2026", "ethiopia", "total_revenue"),
        "eth_h1": {
            "revenue": data.segment(data.H1, "ethiopia", "total_revenue"),
            "ebitda": data.segment(data.H1, "ethiopia", "ebitda"),
            "capex": data.segment(data.H1, "ethiopia", "capex"),
        },
        # finance cost run-rates (annualised H1 FY2027)
        "kenya_net_finance": 2.0 * kfin,
        "eth_net_finance": 2.0 * (group_nf_h1 - kfin),
        # guidance (KES bn), for checks
        "guidance": fin["guidance"]["FY2027"],
        # FY2026 actuals used by comps
        "fy26_ebitda": data.item("FY2026", "income_statement", "ebitda"),
        "fy26_eps": data.item("FY2026", "income_statement", "basic_eps_kes"),
        "fy26_dps": data.item("FY2026", "income_statement", "dps_total_kes"),
        # forecast assumptions
        "kenya": copy.deepcopy(KENYA),
        "eth_scenarios": copy.deepcopy(ETHIOPIA_SCENARIOS),
    }
    inp.update(copy.deepcopy(VALUATION))
    return inp


# ---------------------------------------------------------------------------
# The assumptions table: (group, label, value text, basis / reasoning)
# Value text is filled from base_inputs() at run time by `assumption_rows()`.
# ---------------------------------------------------------------------------
def assumption_rows(inp: dict | None = None) -> list[dict]:
    i = inp or base_inputs()
    k = i["kenya"]
    sc = i["eth_scenarios"]["base"]
    g = i["guidance"]

    def pct(x, d=1):
        return f"{x * 100:.{d}f}%"

    def path(xs, d=1):
        return " / ".join("-" if x is None else pct(x, d) for x in xs)

    rows = [
        # Kenya operating forecast
        ("Kenya forecast", "Revenue growth FY27-FY31", path(k["rev_growth"]),
         "FY27: H1 FY27 Kenya total revenue grew 12.5% YoY (s18 slide 52); 10.5% for the full year implies about 8.6% in H2, "
         "in line with FY26 growth of 8.1%. Then fades by 1pp a year towards the 6% terminal rate. FY22-FY26 Kenya revenue CAGR was 8.4%."),
        ("Kenya forecast", "EBIT margin FY27-FY31", path(k["ebit_margin"]),
         f"FY27 margin 43.7% puts Kenya EBIT at about KES 199bn, the top of guidance ({g['kenya_ebit_bn'][0]}-{g['kenya_ebit_bn'][1]}bn), "
         "because H1 Kenya EBIT grew 13.7% (the mid-point would need H2 growth of only 2.6%). From FY28 held at 44.0%, "
         "just under FY26's 44.2% and H1 FY27's 45.6%: no further margin expansion is assumed."),
        ("Kenya forecast", "D&A % of revenue", pct(k["da_pct"]),
         "FY26 Kenya D&A was 12.5% of revenue (EBITDA 233.9bn less EBIT 182.3bn); H1 FY27 12.1%."),
        ("Kenya forecast", "Capex FY27 (KES m)", f"{k['capex_fy27']:,.0f}",
         f"Mid-point of FY27 Kenya capex guidance KES {g['kenya_capex_bn'][0]}-{g['kenya_capex_bn'][1]}bn (s1 p.7)."),
        ("Kenya forecast", "Capex % of revenue FY28-FY31", path(k["capex_pct"]),
         "Average Kenya capex intensity FY22-FY26 was 13.5% (range 13.1%-13.8%)."),
        ("Kenya forecast", "New leases (RoU additions) % of revenue", pct(k["lease_pct"]),
         "Lease liabilities are treated as debt, so new leases are deducted like capex. FY26 Group RoU depreciation "
         "was 2.0% of revenue; Kenya's H1 FY27 lease outflow in its FCF table was 4.4bn, also 2.0% of revenue (s17 p.24)."),
        ("Kenya forecast", "Working capital investment % of incremental revenue", pct(k["nwc_pct"]),
         "Safaricom runs negative working capital (FY26 inventories + receivables - current payables = -39.2bn), "
         "which would release cash as it grows. We conservatively assume none."),
        ("Kenya forecast", "Cash tax rate on EBIT", pct(i["tax_rate"]),
         "Kenya statutory corporate tax 30% (PwC, m15). Kenya's H1 FY27 implied rate was about 31.6% (PAT 66.3bn on PBT of about 96.8bn, s18 slide 52 and s17 p.24), so 30% is slightly generous."),
        # Valuation
        ("Valuation", "Valuation date", i["valuation_date"],
         "Net debt is taken at 30 Sep 2026 (latest balance sheet). Only cash flows after that date are counted: "
         "H2 FY27 = FY27E less H1 FY27 actual on the same definition. Mid-period discounting from 31 Dec 2026."),
        ("Valuation", "Terminal growth (KES, nominal)", pct(i["terminal_growth"]),
         "IMF WEO (Oct 2026) sees Kenyan inflation at 5.0% and real GDP growth at 5.0% in 2031 (about 10% nominal). "
         "We use 5.0% inflation + 1.0% real growth for a mature, high-share business. Rock IB used 5.0%."),
        ("Valuation", "Cost of equity method", "Damodaran local-currency build",
         "Ke = (KES 10y yield - Kenya default spread) + beta x (mature ERP + Kenya CRP). Removing the default spread "
         "from the KES yield stops country risk being counted twice. Alternatives are shown in the WACC sheet."),
        ("Valuation", "Beta", f"{i['beta']:.2f}",
         "Bloomberg adjusted beta, 1-year weekly vs NSE 20 (Rock IB, Jul 2026). Peer 5y betas 0.28-0.82."),
        ("Valuation", "Pre-tax cost of debt", pct(i["kd_pre_tax"], 2),
         "Coupon on Safaricom's KES 20bn 5-year Green MTN (Dec 2025); Kenyan bank facilities averaged 10.6% in FY26 (AR note 16)."),
        ("Valuation", "Capital structure", "Market values, 30 Sep 2026 debt",
         "Equity = 33.55 x 40.07bn shares. Debt = borrowings 139.1bn + lease liabilities & licence payables 94.8bn."),
        # Ethiopia
        ("Ethiopia (base scenario)", "Revenue growth FY27-FY31", path(sc["rev_growth"], 0),
         "H1 FY27 Ethiopia total revenue +74.2% YoY in KES (s18 slide 52); FY27 +40% because H1 comparatives get tougher. "
         "IMF sees Ethiopian nominal GDP growth of about 21% in 2027, so growth fades to 20% by FY31."),
        ("Ethiopia (base scenario)", "EBITDA margin FY27-FY31", path(sc["ebitda_margin"], 0),
         "H1 FY27 EBITDA margin was -3.9%; management's target is EBITDA break-even. FY27 at 5% with "
         "D&A of 15bn gives EBIT of about -13.8bn, inside guidance (-15 to -12bn). Margin ramps to 33% by FY31, "
         "still below the 40%+ typical of mature African operators."),
        ("Ethiopia (base scenario)", "Capex", f"FY27 {sc['capex_fy27']:,.0f}; then " + path(sc["capex_pct"], 0),
         "FY27: mid-point of guidance KES 6-9bn. Then a falling share of revenue as the network build-out matures."),
        ("Ethiopia (base scenario)", "Exit EV/EBITDA at FY31", "Peer median (excl. Vodacom)",
         "Median trailing EV/EBITDA of MTN Group, Airtel Africa and MTN Nigeria (StockAnalysis, 29 Dec 2026). Bear uses the lowest, bull the highest incl. Vodacom."),
        ("Ethiopia (base scenario)", "Discount rate", "KES riskless + 1.0 x (mature ERP + Ethiopia CRP)",
         "Same build as Kenya but with Ethiopia's 11.66% CRP and a beta of 1.0 (start-up, loss-making, all-equity). About 22%."),
        ("Ethiopia (base scenario)", "Safaricom ownership", pct(i["eth_ownership"], 2),
         "Effective interest in Safaricom Ethiopia at 30 Sep 2026 (s17 p.27). The other 45.91% is non-controlling interest. "
         "Ethiopia's equity value is floored at zero (limited liability): the parental guarantees Safaricom discloses cover STE's network vendors (AR note 32 xi), not its bank debt."),
        ("Ethiopia (base scenario)", "Ethiopia D&A (excl. IAS 29), KES m", f"{i['eth_da']:,.0f} a year",
         "FY26 Ethiopia D&A of 22.4bn less 7.4bn IAS 29 unwinding. Used only for the P&L/EPS forecast, not the DCF."),
        # Group P&L for EPS / DDM / P/E
        ("Group P&L", "Net finance cost (KES m a year)",
         f"Kenya {i['kenya_net_finance']:,.1f}; Ethiopia & other {i['eth_net_finance']:,.1f}",
         "H1 FY27 actuals x 2: Kenya net finance cost -4,988.2 (s17 p.24); Group -9,910.3 less Kenya."),
        ("Group P&L", "Dividend payout ratio", pct(i["payout"], 0),
         "FY22-FY26 payout averaged 77% (FY26 84%). Used for the DDM cross-check."),
        ("Group P&L", "IAS 29", "Excluded from forecasts",
         "Guidance excludes IAS 29. The unwinding is non-cash (mainly extra Ethiopia D&A), so it does not touch the DCF."),
        ("Rating", "Rule", f"Buy > +{i['buy_above'] * 100:.0f}%; Hold {i['sell_below'] * 100:.0f}% to +{i['buy_above'] * 100:.0f}%; Sell < {i['sell_below'] * 100:.0f}%",
         "Upside = target price / last close (33.55 on 29 Dec 2026) - 1."),
    ]
    return [dict(group=r[0], label=r[1], value=r[2], basis=r[3]) for r in rows]
