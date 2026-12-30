"""Export the data the live demo needs, plus Python reference values for its parity check.

    python scripts/build_all.py --demo <path to safaricom-valuation-demo>

writes <demo>/src/data/model.json (inputs + fixed football-field rows) and
<demo>/scripts/reference/expected.json (target prices computed here for a grid
of slider positions). The demo's own JavaScript must reproduce every one.
"""
from __future__ import annotations

import itertools
import json
from pathlib import Path

from . import model
from .assumptions import assumption_rows


def demo_value(inp: dict, wacc: float, g: float, margin: float, capex: float, eth_share: float) -> dict:
    kd = model.kenya_dcf(inp, wacc, g, margin, capex)
    tp = model.per_share(kd["ev"], eth_share, inp)
    inner = [model.per_share(model.kenya_dcf(inp, wacc + dw, g + dg, margin, capex)["ev"], eth_share, inp)
             for dw in (-0.01, 0.0, 0.01) for dg in (-0.01, 0.0, 0.01)]
    return {"kenya_ev": kd["ev"], "target_price": tp, "upside": tp / inp["share_price"] - 1,
            "rating": model.rating(tp / inp["share_price"] - 1, inp), "dcf_low": min(inner), "dcf_high": max(inner)}


def export(res: dict, demo_dir: Path) -> dict:
    inp = res["inputs"]
    eth = res["ethiopia"]
    k = inp["kenya"]
    payload = {
        "version": "2026-12-30",
        "disclaimer": "Independent student project, not investment advice",
        "price_date": inp["price_date"],
        "share_price": inp["share_price"],
        "shares_m": inp["shares_m"],
        "kenya_net_debt": inp["kenya_net_debt"],
        "associates": inp["associates"],
        "buy_above": inp["buy_above"],
        "sell_below": inp["sell_below"],
        "first_period_mid": inp["first_period_mid"],
        "tax_rate": inp["tax_rate"],
        "kenya": {"rev_fy26": inp["kenya_rev_fy26"], "rev_growth": k["rev_growth"], "ebit_margin": k["ebit_margin"],
                  "da_pct": k["da_pct"], "capex_fy27": k["capex_fy27"], "capex_pct": k["capex_pct"], "lease_pct": k["lease_pct"],
                  "nwc_pct": k["nwc_pct"], "h1": inp["kenya_h1"]},
        "base": {"wacc": res["wacc"]["wacc"], "ke": res["wacc"]["ke"], "g": inp["terminal_growth"],
                 "margin": k["ebit_margin"][1], "capex": k["capex_pct"][1], "eth": inp["eth_active"],
                 "target_price": res["bridge"]["target_price"], "kenya_ev": res["bridge"]["kenya_ev"],
                 "upside": res["bridge"]["upside"], "rating": res["bridge"]["rating"]},
        "wacc_build": {"rf": inp["rf"], "default_spread": inp["kenya_default_spread"], "beta": inp["beta"],
                       "mature_erp": inp["mature_erp"], "crp": inp["kenya_crp"], "kd": inp["kd_pre_tax"],
                       "we": res["wacc"]["we"], "wd": res["wacc"]["wd"]},
        "wacc_alternatives": [{"method": a["method"], "label": a["label"], "wacc": a["wacc"], "ke": a["ke"]} for a in res["wacc_alternatives"]],
        "ethiopia": {n: {"ev": eth[n]["ev"], "equity_100": eth[n]["equity_100"], "scom_share": eth[n]["scom_share"],
                         "exit_multiple": eth[n]["exit_multiple"]} for n in ("bear", "base", "bull")},
        "ethiopia_rate": res["ethiopia_rate"],
        "ethiopia_net_debt": inp["ethiopia_net_debt"],
        "eth_ownership": inp["eth_ownership"],
        "football_fixed": res["football_field"][2:],
        "comps_range": res["comps"]["range"],
        "assumptions": assumption_rows(inp),
    }
    payload["ethiopia"]["zero"] = {"ev": None, "equity_100": 0.0, "scom_share": 0.0, "exit_multiple": None}

    waccs = [0.13, 0.15, res["wacc"]["wacc"], 0.18, 0.20]
    gs = [0.04, 0.05, 0.06, 0.07, 0.08]
    margins = [0.40, 0.44, 0.48]
    capexes = [0.11, 0.135, 0.16]
    eths = ["zero", "bear", "base", "bull"]
    cases = []
    for w, g, m, c, e in itertools.product(waccs, gs, margins, capexes, eths):
        share = payload["ethiopia"][e]["scom_share"]
        v = demo_value(inp, w, g, m, c, share)
        cases.append({"wacc": w, "g": g, "margin": m, "capex": c, "eth": e, **v})
    ref = {"version": payload["version"], "cases": cases}

    (demo_dir / "src" / "data").mkdir(parents=True, exist_ok=True)
    (demo_dir / "scripts" / "reference").mkdir(parents=True, exist_ok=True)
    (demo_dir / "src" / "data" / "model.json").write_text(json.dumps(payload, indent=1), encoding="utf-8")
    (demo_dir / "scripts" / "reference" / "expected.json").write_text(json.dumps(ref), encoding="utf-8")
    return {"cases": len(cases)}
