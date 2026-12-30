"""The valuation engine.

Read top to bottom it follows the method:

1. cost of capital (WACC), with alternative equity-risk-premium treatments
2. Kenya forecast FY2027-FY2031 and free cash flow to the firm (FCFF)
3. Kenya DCF (mid-period discounting, Gordon-growth terminal value)
4. Ethiopia scenarios (bear / base / bull), valued separately at a higher rate
5. sum-of-the-parts equity bridge -> target price -> rating
6. sensitivity grids, comparables, dividend discount model, football field

Everything is plain Python floats so every step can be checked by hand and
mirrored one-for-one by the Excel formulas in excel.py.
"""
from __future__ import annotations

import statistics

from . import data
from .assumptions import FORECAST_YEARS, base_inputs

N = len(FORECAST_YEARS)


# ---------------------------------------------------------------------------
# 1. Cost of capital
# ---------------------------------------------------------------------------
KE_METHODS = {
    "kes_mature": "KES 10y yield + beta x mature ERP (no country premium beyond the yield)",
    "damodaran": "BASE: (KES 10y yield - Kenya default spread) + beta x (mature ERP + Kenya CRP)",
    "kes_plus_excess_crp": "KES 10y yield + beta x (mature ERP + (Kenya CRP - default spread))",
    "usd_build": "USD build: (Kenya 2036 USD Eurobond yield - default spread) + beta x total ERP, converted to KES by the KES/USD sovereign yield ratio",
    "full_stack": "KES 10y yield + beta x (mature ERP + full Kenya CRP) - counts country risk twice (shown, not used)",
}


def cost_of_equity(inp: dict, method: str | None = None) -> float:
    m = method or inp["ke_method"]
    rf, ds, b = inp["rf"], inp["kenya_default_spread"], inp["beta"]
    erp, crp = inp["mature_erp"], inp["kenya_crp"]
    if m == "damodaran":
        return (rf - ds) + b * (erp + crp)
    if m == "kes_mature":
        return rf + b * erp
    if m == "kes_plus_excess_crp":
        return rf + b * (erp + crp - ds)
    if m == "full_stack":
        return rf + b * (erp + crp)
    if m == "usd_build":
        usd_y = inp["usd_sovereign_yield"]
        ke_usd = (usd_y - ds) + b * (erp + crp)
        return (1 + ke_usd) * (1 + rf) / (1 + usd_y) - 1
    raise ValueError(f"unknown cost-of-equity method {m!r}")


def wacc(inp: dict, method: str | None = None) -> dict:
    ke = cost_of_equity(inp, method)
    e = inp["share_price"] * inp["shares_m"]
    d = inp["gross_debt"]
    we, wd = e / (e + d), d / (e + d)
    kd_after = inp["kd_pre_tax"] * (1 - inp["tax_rate"])
    return {
        "ke": ke,
        "kd_pre_tax": inp["kd_pre_tax"],
        "kd_after_tax": kd_after,
        "equity_value_mkt": e,
        "debt": d,
        "we": we,
        "wd": wd,
        "wacc": we * ke + wd * kd_after,
    }


def ethiopia_rate(inp: dict) -> float:
    return (inp["rf"] - inp["kenya_default_spread"]) + inp["eth_beta"] * (inp["mature_erp"] + inp["ethiopia_crp"])


def periods(inp: dict) -> tuple[list[float], float]:
    """Mid-period discount times (years from the valuation date) and the terminal-value time.

    H2 FY2027 (1 Oct 2026 - 31 Mar 2027) has its mid-point on 31 Dec 2026 = valuation date.
    FY2028's mid-point is 30 Sep 2027 (0.75 years), and so on. The terminal value sits at the
    end of FY2031 (31 Mar 2031), half a year after FY2031's mid-point.
    """
    first = inp["first_period_mid"]
    p = [first] + [first + 0.75 + k for k in range(N - 1)]
    return p, p[-1] + 0.5


# ---------------------------------------------------------------------------
# 2. Kenya forecast and FCFF
# ---------------------------------------------------------------------------
def kenya_forecast(inp: dict, margin_from_fy28: float | None = None, capex_from_fy28: float | None = None) -> list[dict]:
    k = inp["kenya"]
    t = inp["tax_rate"]
    rows = []
    prev = inp["kenya_rev_fy26"]
    for i, fy in enumerate(FORECAST_YEARS):
        rev = prev * (1 + k["rev_growth"][i])
        margin = k["ebit_margin"][i] if (i == 0 or margin_from_fy28 is None) else margin_from_fy28
        ebit = rev * margin
        da = rev * k["da_pct"]
        if i == 0:
            capex = k["capex_fy27"]
        else:
            capex = rev * (k["capex_pct"][i] if capex_from_fy28 is None else capex_from_fy28)
        lease = rev * k["lease_pct"]
        dnwc = k["nwc_pct"] * (rev - prev)
        tax = ebit * t
        nopat = ebit - tax
        fcff = nopat + da - capex - lease - dnwc
        rows.append(dict(year=fy, revenue=rev, growth=k["rev_growth"][i], ebit_margin=margin, ebit=ebit, da=da,
                         ebitda=ebit + da, tax=tax, nopat=nopat, capex=capex, lease=lease, dnwc=dnwc, fcff=fcff))
        prev = rev
    return rows


def kenya_h1_fcff(inp: dict) -> float:
    """H1 FY2027 actual FCFF on the model's own definition (same tax, lease and NWC rules)."""
    h = inp["kenya_h1"]
    k = inp["kenya"]
    da = h["ebitda"] - h["ebit"]
    return h["ebit"] * (1 - inp["tax_rate"]) + da - h["capex"] - h["revenue"] * k["lease_pct"]


# ---------------------------------------------------------------------------
# 3. Kenya DCF
# ---------------------------------------------------------------------------
def dcf_value(flows: list[float], terminal_flow: float, rate: float, g: float, inp: dict) -> dict:
    """PV of explicit flows + Gordon terminal value. `flows[0]` is the H2 FY2027 flow."""
    if rate <= g:
        raise ValueError(f"discount rate {rate:.4%} must exceed terminal growth {g:.4%}")
    p, tp = periods(inp)
    dfs = [(1 + rate) ** -t for t in p]
    pvs = [f * d for f, d in zip(flows, dfs)]
    tv = terminal_flow * (1 + g) / (rate - g)
    tv_df = (1 + rate) ** -tp
    return {"periods": p, "tv_period": tp, "discount_factors": dfs, "pv_flows": pvs, "sum_pv_flows": sum(pvs),
            "terminal_value": tv, "tv_discount_factor": tv_df, "pv_terminal_value": tv * tv_df,
            "ev": sum(pvs) + tv * tv_df}


def kenya_dcf(inp: dict, rate: float | None = None, g: float | None = None,
              margin_from_fy28: float | None = None, capex_from_fy28: float | None = None) -> dict:
    rate = wacc(inp)["wacc"] if rate is None else rate
    g = inp["terminal_growth"] if g is None else g
    rows = kenya_forecast(inp, margin_from_fy28, capex_from_fy28)
    h1 = kenya_h1_fcff(inp)
    flows = [rows[0]["fcff"] - h1] + [r["fcff"] for r in rows[1:]]
    out = dcf_value(flows, rows[-1]["fcff"], rate, g, inp)
    out.update(rows=rows, h1_fcff=h1, flows=flows, wacc=rate, g=g,
               tv_share_of_ev=out["pv_terminal_value"] / out["ev"],
               implied_exit_ev_ebitda=out["terminal_value"] / rows[-1]["ebitda"])
    return out


# ---------------------------------------------------------------------------
# 4. Ethiopia scenarios
# ---------------------------------------------------------------------------
def peer_multiple(rule: str) -> float:
    ex_vod = [p["ev_ebitda"] for p in data.peers() if not p["name"].startswith("Vodacom")]
    allp = [p["ev_ebitda"] for p in data.peers()]
    return {"min": min(ex_vod), "median": statistics.median(ex_vod), "max_all": max(allp)}[rule]


def ethiopia_scenario(inp: dict, name: str) -> dict:
    sc = inp["eth_scenarios"][name]
    rate = ethiopia_rate(inp)
    prev = inp["eth_rev_fy26"]
    rows = []
    for i, fy in enumerate(FORECAST_YEARS):
        rev = prev * (1 + sc["rev_growth"][i])
        ebitda = rev * sc["ebitda_margin"][i]
        capex = sc["capex_fy27"] if i == 0 else rev * sc["capex_pct"][i]
        rows.append(dict(year=fy, revenue=rev, ebitda=ebitda, capex=capex, fcf=ebitda - capex))
        prev = rev
    h1 = inp["eth_h1"]["ebitda"] - inp["eth_h1"]["capex"]
    flows = [rows[0]["fcf"] - h1] + [r["fcf"] for r in rows[1:]]
    p, tp = periods(inp)
    pv = sum(f * (1 + rate) ** -t for f, t in zip(flows, p))
    mult = peer_multiple(sc["multiple_rule"])
    tv = rows[-1]["ebitda"] * mult
    pv_tv = tv * (1 + rate) ** -tp
    ev = pv + pv_tv
    equity_100 = max(0.0, ev - inp["ethiopia_net_debt"])
    return dict(name=name, rows=rows, h1_fcf=h1, flows=flows, rate=rate, exit_multiple=mult, terminal_value=tv,
                pv_flows=pv, pv_terminal_value=pv_tv, ev=ev, net_debt=inp["ethiopia_net_debt"],
                equity_100=equity_100, nci=equity_100 * (1 - inp["eth_ownership"]),
                scom_share=equity_100 * inp["eth_ownership"])


# ---------------------------------------------------------------------------
# 5. Bridge, target price, rating
# ---------------------------------------------------------------------------
def rating(upside: float, inp: dict) -> str:
    if upside > inp["buy_above"]:
        return "BUY"
    if upside < inp["sell_below"]:
        return "SELL"
    return "HOLD"


def per_share(kenya_ev: float, eth_scom_share: float, inp: dict) -> float:
    equity = kenya_ev - inp["kenya_net_debt"] + inp["associates"] + eth_scom_share
    return equity / inp["shares_m"]


def bridge(inp: dict, kdcf: dict, eth: dict) -> dict:
    kenya_equity = kdcf["ev"] - inp["kenya_net_debt"]
    equity = kenya_equity + inp["associates"] + eth["scom_share"]
    tp = equity / inp["shares_m"]
    up = tp / inp["share_price"] - 1
    group_ev = kdcf["ev"] + eth["ev"]
    return {
        "kenya_ev": kdcf["ev"],
        "kenya_net_debt": inp["kenya_net_debt"],
        "kenya_equity": kenya_equity,
        "ethiopia_ev_100": eth["ev"],
        "ethiopia_net_debt": inp["ethiopia_net_debt"],
        "ethiopia_equity_100": eth["equity_100"],
        "ethiopia_nci": eth["nci"],
        "ethiopia_scom_share": eth["scom_share"],
        "associates": inp["associates"],
        "equity_value": equity,
        "shares_m": inp["shares_m"],
        "target_price": tp,
        "share_price": inp["share_price"],
        "upside": up,
        "rating": rating(up, inp),
        # the same bridge written the 'group' way: EV - net debt - NCI + associates
        "group_ev": group_ev,
        "group_net_debt": inp["group_net_debt"],
        # Ethiopia debt Safaricom does not bear if Ethiopia's equity is floored at zero
        "ethiopia_floor_adjustment": max(0.0, inp["ethiopia_net_debt"] - eth["ev"]),
        "market_cap": inp["share_price"] * inp["shares_m"],
    }


# ---------------------------------------------------------------------------
# 6. Sensitivities
# ---------------------------------------------------------------------------
# The same five steps are added to the base WACC, the base terminal growth and the
# base FY2028 Kenya EBIT margin, so the centre of every grid is the base case.
WACC_STEPS = [-0.02, -0.01, 0.0, 0.01, 0.02]


def sensitivities(inp: dict, base_wacc: float, eth_share: float) -> dict:
    waccs = [base_wacc + s for s in WACC_STEPS]
    g_grid = [inp["terminal_growth"] + s for s in WACC_STEPS]
    margin_grid = [inp["kenya"]["ebit_margin"][1] + s for s in WACC_STEPS]
    wg = [[per_share(kenya_dcf(inp, w, g)["ev"], eth_share, inp) for g in g_grid] for w in waccs]
    wm = [[per_share(kenya_dcf(inp, w, None, m)["ev"], eth_share, inp) for w in waccs] for m in margin_grid]
    inner = [wg[r][c] for r in (1, 2, 3) for c in (1, 2, 3)]
    return {"waccs": waccs, "g_grid": g_grid, "margin_grid": margin_grid,
            "wacc_x_g": wg, "margin_x_wacc": wm,
            "dcf_range": [min(inner), max(inner)],
            "full_grid_range": [min(min(r) for r in wg), max(max(r) for r in wg)]}


# ---------------------------------------------------------------------------
# Group P&L forecast (for EPS, DPS, P/E and the DDM)
# ---------------------------------------------------------------------------
def group_pnl(inp: dict, krows: list[dict], eth: dict) -> list[dict]:
    t = inp["tax_rate"]
    own = inp["eth_ownership"]
    out = []
    for kr, er in zip(krows, eth["rows"]):
        eth_ebit = er["ebitda"] - inp["eth_da"]
        k_pbt = kr["ebit"] + inp["kenya_net_finance"]
        k_pat = k_pbt * (1 - t)
        e_pat = eth_ebit + inp["eth_net_finance"]          # no tax: Ethiopia is loss-making
        owners = k_pat + own * e_pat
        eps = owners / inp["shares_m"]
        out.append(dict(year=kr["year"], revenue=kr["revenue"] + er["revenue"], ebitda=kr["ebitda"] + er["ebitda"],
                        kenya_ebit=kr["ebit"], ethiopia_ebit=eth_ebit, ebit=kr["ebit"] + eth_ebit,
                        net_finance=inp["kenya_net_finance"] + inp["eth_net_finance"],
                        kenya_pat=k_pat, ethiopia_pat=e_pat, pat=k_pat + e_pat, nci=(1 - own) * e_pat,
                        owners_profit=owners, eps=eps, dps=eps * inp["payout"]))
    return out


# ---------------------------------------------------------------------------
# Comparables
# ---------------------------------------------------------------------------
def comps(inp: dict, pnl: list[dict]) -> dict:
    peers = data.peers()
    ex = [p for p in peers if not p["name"].startswith("Vodacom")]
    med = statistics.median
    ev_ebitda = med([p["ev_ebitda"] for p in ex])
    pe_trailing = med([p["pe_trailing"] for p in ex])
    pe_forward = med([p["pe_forward"] for p in ex])
    adj = -inp["group_net_debt"] - inp["nci_book"] + inp["associates"]

    def from_ev(mult, ebitda):
        return (mult * ebitda + adj) / inp["shares_m"]

    fy27 = pnl[0]
    methods = {
        "ev_ebitda_fy26a": {"label": "EV/EBITDA (trailing peers) x FY26A EBITDA", "multiple": ev_ebitda,
                            "metric": inp["fy26_ebitda"], "price": from_ev(ev_ebitda, inp["fy26_ebitda"]),
                            "low": from_ev(min(p["ev_ebitda"] for p in ex), inp["fy26_ebitda"]),
                            "high": from_ev(max(p["ev_ebitda"] for p in ex), inp["fy26_ebitda"])},
        "ev_ebitda_fy27e": {"label": "EV/EBITDA (trailing peers) x FY27E EBITDA", "multiple": ev_ebitda,
                            "metric": fy27["ebitda"], "price": from_ev(ev_ebitda, fy27["ebitda"]),
                            "low": from_ev(min(p["ev_ebitda"] for p in ex), fy27["ebitda"]),
                            "high": from_ev(max(p["ev_ebitda"] for p in ex), fy27["ebitda"])},
        "pe_fy27e": {"label": "P/E (forward peers) x FY27E EPS", "multiple": pe_forward,
                     "metric": fy27["eps"], "price": pe_forward * fy27["eps"],
                     "low": min(p["pe_forward"] for p in ex) * fy27["eps"],
                     "high": max(p["pe_forward"] for p in ex) * fy27["eps"]},
        "pe_fy26a": {"label": "P/E (trailing peers) x FY26A EPS - distorted, not in range", "multiple": pe_trailing,
                     "metric": inp["fy26_eps"], "price": pe_trailing * inp["fy26_eps"],
                     "low": min(p["pe_trailing"] for p in ex) * inp["fy26_eps"],
                     "high": max(p["pe_trailing"] for p in ex) * inp["fy26_eps"]},
    }
    core = [methods[k]["price"] for k in ("ev_ebitda_fy26a", "ev_ebitda_fy27e", "pe_fy27e")]
    mcap = inp["share_price"] * inp["shares_m"]
    scom_ev = mcap + inp["group_net_debt"] + inp["nci_book"] - inp["associates"]
    vod = next(p for p in peers if p["name"].startswith("Vodacom"))
    return {
        "peer_medians_ex_vodacom": {"ev_ebitda": ev_ebitda, "pe_trailing": pe_trailing, "pe_forward": pe_forward},
        "vodacom": {"ev_ebitda": vod["ev_ebitda"], "pe_trailing": vod["pe_trailing"], "pe_forward": vod["pe_forward"],
                    "pe_fy27e_price_using_vodacom_forward": vod["pe_forward"] * fy27["eps"]},
        "bridge_adjustment": adj,
        "methods": methods,
        "range": [min(core), max(core)],
        "midpoint": sum(core) / len(core),
        "scom_at_market": {"ev": scom_ev, "ev_ebitda_fy26a": scom_ev / inp["fy26_ebitda"],
                           "ev_ebitda_fy27e": scom_ev / fy27["ebitda"],
                           "pe_fy26a": inp["share_price"] / inp["fy26_eps"],
                           "pe_fy27e": inp["share_price"] / fy27["eps"],
                           "dividend_yield_fy26": inp["fy26_dps"] / inp["share_price"],
                           "dividend_yield_fy27e": fy27["dps"] / inp["share_price"]},
    }


# ---------------------------------------------------------------------------
# Dividend discount model (cross-check)
# ---------------------------------------------------------------------------
def ddm(inp: dict, pnl: list[dict], ke: float, g: float | None = None) -> dict:
    g = inp["terminal_growth"] if g is None else g
    if ke <= g:
        raise ValueError("cost of equity must exceed growth")
    p = [inp["ddm_first_period"] + k for k in range(N)]
    dps = [r["dps"] for r in pnl]
    pv = [d * (1 + ke) ** -t for d, t in zip(dps, p)]
    tv = dps[-1] * (1 + g) / (ke - g)
    pv_tv = tv * (1 + ke) ** -p[-1]
    return {"periods": p, "dps": dps, "pv_dps": pv, "terminal_value": tv, "pv_terminal_value": pv_tv,
            "value": sum(pv) + pv_tv, "ke": ke, "g": g}


# ---------------------------------------------------------------------------
# Run everything
# ---------------------------------------------------------------------------
def run(inp: dict | None = None) -> dict:
    inp = inp or base_inputs()
    w = wacc(inp)
    kd = kenya_dcf(inp, w["wacc"])
    eth = {n: ethiopia_scenario(inp, n) for n in ("bear", "base", "bull")}
    act = eth[inp["eth_active"]]
    br = bridge(inp, kd, act)
    sens = sensitivities(inp, w["wacc"], act["scom_share"])
    pnl = group_pnl(inp, kd["rows"], act)
    cp = comps(inp, pnl)
    dd = ddm(inp, pnl, w["ke"])
    ddm_lo = ddm(inp, pnl, w["ke"] + 0.01, inp["terminal_growth"] - 0.01)["value"]
    ddm_hi = ddm(inp, pnl, w["ke"] - 0.01, inp["terminal_growth"] + 0.01)["value"]

    alt = []
    for m, label in KE_METHODS.items():
        ww = wacc(inp, m)
        alt.append({"method": m, "label": label, "ke": ww["ke"], "wacc": ww["wacc"],
                    "target_price": per_share(kenya_dcf(inp, ww["wacc"])["ev"], act["scom_share"], inp)})
    alt.append({"method": "rock_ib", "label": "Rock Investment Bank's published WACC (context only)",
                "ke": inp["rock_ke"], "wacc": inp["rock_wacc"],
                "target_price": per_share(kenya_dcf(inp, inp["rock_wacc"])["ev"], act["scom_share"], inp)})

    eth_prices = {n: per_share(kd["ev"], e["scom_share"], inp) for n, e in eth.items()}
    eth_prices["zero"] = per_share(kd["ev"], 0.0, inp)

    mkt = data.market()
    tg = mkt["analyst_targets"]
    football = [
        {"label": "DCF (WACC ±1pp, g ±1pp)", "low": sens["dcf_range"][0], "high": sens["dcf_range"][1], "mark": br["target_price"]},
        {"label": "SOTP: Ethiopia at zero → bull", "low": eth_prices["zero"], "high": eth_prices["bull"], "mark": br["target_price"]},
        {"label": "Trading comps (EV/EBITDA, fwd P/E)", "low": cp["range"][0], "high": cp["range"][1], "mark": cp["midpoint"]},
        {"label": "Dividend discount (Ke ±1pp, g ±1pp)", "low": ddm_lo, "high": ddm_hi, "mark": dd["value"]},
        {"label": "52-week trading range", "low": inp["week52_low"], "high": inp["week52_high"], "mark": inp["share_price"]},
        {"label": "Published analyst targets", "low": tg[0]["target_price_kes"], "high": tg[1]["high_kes"], "mark": tg[1]["target_price_kes"]},
    ]

    # guidance cross-checks
    g27 = inp["guidance"]
    k27 = kd["rows"][0]
    e27 = pnl[0]
    checks = {
        "kenya_ebit_fy27_bn": k27["ebit"] / 1000, "kenya_ebit_guidance_bn": g27["kenya_ebit_bn"],
        "kenya_ebit_in_guidance": g27["kenya_ebit_bn"][0] <= k27["ebit"] / 1000 <= g27["kenya_ebit_bn"][1],
        "ethiopia_ebit_fy27_bn": e27["ethiopia_ebit"] / 1000, "ethiopia_ebit_guidance_bn": g27["ethiopia_ebit_bn"],
        "ethiopia_ebit_in_guidance": g27["ethiopia_ebit_bn"][0] <= e27["ethiopia_ebit"] / 1000 <= g27["ethiopia_ebit_bn"][1],
        "group_ebit_fy27_bn": e27["ebit"] / 1000, "group_ebit_guidance_bn": g27["group_ebit_bn"],
        "group_ebit_in_guidance": g27["group_ebit_bn"][0] <= e27["ebit"] / 1000 <= g27["group_ebit_bn"][1],
        "group_capex_fy27_bn": (k27["capex"] + eth["base"]["rows"][0]["capex"]) / 1000, "group_capex_guidance_bn": g27["group_capex_bn"],
        "wacc_above_g": w["wacc"] > inp["terminal_growth"],
        "consensus_fy27_revenue_bn": mkt["analyst_targets"][1]["fy2027_consensus"]["revenue_kes_bn"],
        "model_fy27_revenue_bn": e27["revenue"] / 1000,
        "consensus_fy27_eps": mkt["analyst_targets"][1]["fy2027_consensus"]["eps_kes"],
        "model_fy27_eps": e27["eps"],
    }

    return {
        "inputs": inp,
        "wacc": w,
        "ethiopia_rate": ethiopia_rate(inp),
        "wacc_alternatives": alt,
        "kenya_dcf": kd,
        "ethiopia": eth,
        "ethiopia_prices": eth_prices,
        "bridge": br,
        "sensitivity": sens,
        "group_pnl": pnl,
        "comps": cp,
        "ddm": dd,
        "ddm_range": [ddm_lo, ddm_hi],
        "football_field": football,
        "checks": checks,
    }
