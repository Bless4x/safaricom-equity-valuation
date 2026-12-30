"""Historical ratio analysis, FY2022-FY2026 (Group, as reported under IFRS).

Definitions (also printed in the Excel Ratios sheet):

* revenue growth      total revenue / prior-year total revenue - 1 (FY2022: n/a, no FY2021 data)
* EBITDA, EBIT margin  EBITDA (or EBIT) / total revenue
* M-PESA share        M-PESA revenue / service revenue (the company's own convention)
* ROE                 profit attributable to owners / closing equity attributable to owners
* ROIC                EBIT x (1 - 30%) / closing invested capital, where invested capital =
                      total equity + borrowings + lease liabilities - cash
* capex / revenue     management capex (segments.group.capex, excl. IAS 29) / total revenue;
                      cash capex (PPE + intangibles + IRUs from the cash-flow statement) shown too
* cash conversion     net cash from operating activities / EBITDA
* OpFCF conversion    (EBITDA - management capex) / EBITDA
* net debt            borrowings (current + non-current) + lease liabilities - cash; "excl. leases" drops leases
* net debt / EBITDA   net debt incl. leases / EBITDA
* payout ratio        total DPS / basic EPS; dividend cover = EPS / DPS

Closing (not average) balances are used for ROE and ROIC so that FY2022 can be
computed the same way as later years; the dataset has no FY2021 balance sheet.
"""
from __future__ import annotations

from . import data

TAX = 0.30


def _g(fy, st, f):
    return data.item(fy, st, f)


def ratios_for(fy: str, prev: str | None) -> dict:
    rev = _g(fy, "income_statement", "total_revenue")
    ebitda = _g(fy, "income_statement", "ebitda")
    ebit = _g(fy, "income_statement", "ebit")
    borrow = _g(fy, "balance_sheet", "borrowings_current") + _g(fy, "balance_sheet", "borrowings_non_current")
    leases = _g(fy, "balance_sheet", "lease_liabilities_current") + _g(fy, "balance_sheet", "lease_liabilities_non_current")
    cash = _g(fy, "balance_sheet", "cash_and_cash_equivalents")
    eq_total = _g(fy, "balance_sheet", "total_equity")
    eq_owners = _g(fy, "balance_sheet", "equity_attributable_to_owners")
    capex_mgmt = data.segment(fy, "group", "capex")
    capex_cash = -_g(fy, "cash_flow", "capex_cash_total")
    eps = _g(fy, "income_statement", "basic_eps_kes")
    dps = _g(fy, "income_statement", "dps_total_kes")
    nd_incl = borrow + leases - cash
    nd_excl = borrow - cash
    invested = eq_total + borrow + leases - cash
    out = {
        "total_revenue": rev,
        "revenue_growth": (rev / _g(prev, "income_statement", "total_revenue") - 1) if prev else None,
        "ebitda_margin": ebitda / rev,
        "ebit_margin": ebit / rev,
        "mpesa_share_of_service_revenue": _g(fy, "income_statement", "mpesa_revenue") / _g(fy, "income_statement", "service_revenue"),
        "roe": _g(fy, "income_statement", "profit_attributable_to_owners") / eq_owners,
        "roic": ebit * (1 - TAX) / invested,
        "capex_to_revenue_mgmt": capex_mgmt / rev,
        "capex_to_revenue_cash": capex_cash / rev,
        "cash_conversion_ocf_to_ebitda": _g(fy, "cash_flow", "net_cash_from_operating_activities") / ebitda,
        "opfcf_conversion": (ebitda - capex_mgmt) / ebitda,
        "net_debt_incl_leases": nd_incl,
        "net_debt_excl_leases": nd_excl,
        "net_debt_to_ebitda": nd_incl / ebitda,
        "payout_ratio": dps / eps,
        "dividend_cover": eps / dps,
        "kenya_ebit_margin": data.segment(fy, "kenya", "ebit") / data.segment(fy, "kenya", "total_revenue"),
        "kenya_capex_to_revenue": data.segment(fy, "kenya", "capex") / data.segment(fy, "kenya", "total_revenue"),
        "kenya_da_to_revenue": (data.segment(fy, "kenya", "ebitda") - data.segment(fy, "kenya", "ebit")) / data.segment(fy, "kenya", "total_revenue"),
    }
    return out


def ratio_table() -> dict:
    years = data.HIST_YEARS
    return {fy: ratios_for(fy, years[i - 1] if i > 0 else None) for i, fy in enumerate(years)}


RATIO_LABELS = {
    "revenue_growth": "Revenue growth",
    "ebitda_margin": "EBITDA margin",
    "ebit_margin": "EBIT margin",
    "mpesa_share_of_service_revenue": "M-PESA share of service revenue",
    "roe": "ROE (owners' profit / closing owners' equity)",
    "roic": "ROIC (EBIT x 70% / closing invested capital)",
    "capex_to_revenue_mgmt": "Capex / revenue (management capex)",
    "capex_to_revenue_cash": "Capex / revenue (cash-flow statement)",
    "cash_conversion_ocf_to_ebitda": "Cash conversion (operating cash flow / EBITDA)",
    "opfcf_conversion": "Operating FCF conversion ((EBITDA - capex) / EBITDA)",
    "net_debt_incl_leases": "Net debt incl. leases (KES m)",
    "net_debt_excl_leases": "Net debt excl. leases (KES m)",
    "net_debt_to_ebitda": "Net debt (incl. leases) / EBITDA (x)",
    "payout_ratio": "Payout ratio (DPS / EPS)",
    "dividend_cover": "Dividend cover (EPS / DPS, x)",
    "kenya_ebit_margin": "Kenya segment EBIT margin",
    "kenya_capex_to_revenue": "Kenya segment capex / revenue",
    "kenya_da_to_revenue": "Kenya segment D&A / revenue",
}
