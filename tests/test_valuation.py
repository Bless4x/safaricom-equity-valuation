"""Tests for the Safaricom valuation.

Run:  pytest -q
The Excel test needs Windows + Microsoft Excel (pywin32) and is skipped elsewhere.
"""
from __future__ import annotations

import copy
import json
import math
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from scomval import data, excel, excel_check, history, model  # noqa: E402
from scomval.assumptions import base_inputs  # noqa: E402

FIN = json.loads((ROOT / "data" / "financials.json").read_text(encoding="utf-8"))


@pytest.fixture(scope="module")
def res():
    return model.run()


# ---------------------------------------------------------------- historicals
def test_historicals_in_workbook_equal_json(tmp_path, res):
    path = tmp_path / "m.xlsx"
    checks = excel.build(path, res)
    wb = load_workbook(path)  # formulas, not values: historical cells are typed inputs
    n = 0
    for key, (sheet, cell, expected) in checks.items():
        if not key.startswith("hist."):
            continue
        _, fy, *rest = key.split(".")
        if rest[0] == "segments":
            truth = FIN["years"][fy]["segments"][rest[1]][rest[2]]
        else:
            truth = FIN["years"][fy][rest[0]][rest[1]]
        assert wb[sheet][cell].value == truth == expected, key
        n += 1
    assert n > 400


def test_engine_reads_json_values():
    inp = base_inputs()
    assert inp["kenya_rev_fy26"] == FIN["years"]["FY2026"]["segments"]["kenya"]["total_revenue"]
    assert inp["kenya_h1"]["ebit"] == FIN["years"]["H1FY2027"]["segments"]["kenya"]["ebit"]
    assert inp["eth_h1"]["capex"] == FIN["years"]["H1FY2027"]["segments"]["ethiopia"]["capex"]
    assert inp["shares_m"] * 1e6 == 40065428000
    assert inp["share_price"] == 33.55
    assert inp["fy26_ebitda"] == FIN["years"]["FY2026"]["income_statement"]["ebitda"]
    assert inp["associates"] == FIN["years"]["H1FY2027"]["balance_sheet"]["investments_in_associates_jv"]


@pytest.mark.parametrize("fy", data.HIST_YEARS + [data.H1])
def test_statements_reconcile(fy):
    y = FIN["years"][fy]
    i, b = y["income_statement"], y["balance_sheet"]
    tol = 0.11
    assert abs(i["ebitda"] + i["depreciation_amortisation"] - i["ebit"]) < tol            # EBITDA - D&A = EBIT
    assert abs(i["total_revenue"] + i["direct_costs"] + i["expected_credit_losses"] + i["other_operating_expenses"] - i["ebitda"]) < tol
    assert abs(i["profit_before_tax"] + i["income_tax"] - i["profit_after_tax"]) < tol
    assert abs(i["profit_attributable_to_owners"] + i["non_controlling_interest"] - i["profit_after_tax"]) < tol
    assert abs(b["total_equity"] + b["total_liabilities"] - b["total_assets"]) < tol
    assert abs(b["equity_attributable_to_owners"] + b["non_controlling_interests"] - b["total_equity"]) < tol
    other = (i.get("fair_value_investment_property") or 0) + (i.get("hyperinflation_monetary_gain") or 0)
    assert abs(i["ebit"] + i["net_finance_cost"] + i["share_of_associates_jv"] + other - i["profit_before_tax"]) < tol


def test_ratios_match_hand_calc():
    rt = history.ratio_table()
    i = FIN["years"]["FY2026"]["income_statement"]
    b = FIN["years"]["FY2026"]["balance_sheet"]
    assert rt["FY2026"]["ebit_margin"] == pytest.approx(146321.9 / 427559.1)
    assert rt["FY2026"]["revenue_growth"] == pytest.approx(427559.1 / 388688.9 - 1)
    assert rt["FY2026"]["net_debt_incl_leases"] == pytest.approx(139810.2, abs=0.05)   # = booklet net debt
    assert rt["FY2026"]["payout_ratio"] == pytest.approx(2.0 / 2.39)
    assert rt["FY2026"]["roe"] == pytest.approx(i["profit_attributable_to_owners"] / b["equity_attributable_to_owners"])
    assert rt["FY2022"]["revenue_growth"] is None


# ---------------------------------------------------------------- DCF maths
def _independent_price(inp, wacc, g, eth_share):
    """Re-implementation from first principles, without model.py helpers."""
    k, t = inp["kenya"], inp["tax_rate"]
    rev = inp["kenya_rev_fy26"]
    fcff = []
    for i in range(5):
        new = rev * (1 + k["rev_growth"][i])
        ebit = new * k["ebit_margin"][i]
        capex = k["capex_fy27"] if i == 0 else new * k["capex_pct"][i]
        fcff.append(ebit * (1 - t) + new * k["da_pct"] - capex - new * k["lease_pct"] - k["nwc_pct"] * (new - rev))
        rev = new
    h = inp["kenya_h1"]
    h1 = h["ebit"] * (1 - t) + (h["ebitda"] - h["ebit"]) - h["capex"] - h["revenue"] * k["lease_pct"]
    flows = [fcff[0] - h1] + fcff[1:]
    times = [0.0, 0.75, 1.75, 2.75, 3.75]
    ev = sum(f / (1 + wacc) ** tt for f, tt in zip(flows, times))
    ev += fcff[-1] * (1 + g) / (wacc - g) / (1 + wacc) ** 4.25
    return ev, (ev - inp["kenya_net_debt"] + inp["associates"] + eth_share) / inp["shares_m"]


def test_dcf_independently_recomputed(res):
    inp = res["inputs"]
    ev, tp = _independent_price(inp, res["wacc"]["wacc"], inp["terminal_growth"], res["bridge"]["ethiopia_scom_share"])
    assert ev == pytest.approx(res["kenya_dcf"]["ev"], rel=1e-12)
    assert tp == pytest.approx(res["bridge"]["target_price"], abs=1e-9)


def test_wacc_build(res):
    inp = res["inputs"]
    ke = (0.125 - 0.0637) + 0.86 * (0.0423 + 0.0971)
    e = 33.55 * 40065.428
    d = 139070.6 + 94808.5
    wacc = e / (e + d) * ke + d / (e + d) * 0.104 * 0.7
    assert res["wacc"]["ke"] == pytest.approx(ke, abs=1e-12)
    assert res["wacc"]["wacc"] == pytest.approx(wacc, abs=1e-12)
    assert res["ethiopia_rate"] == pytest.approx((0.125 - 0.0637) + 1.0 * (0.0423 + 0.1166))


def test_bridge_adds_up(res):
    br = res["bridge"]
    assert br["equity_value"] == pytest.approx(br["kenya_ev"] - br["kenya_net_debt"] + br["ethiopia_scom_share"] + br["associates"])
    group_way = br["group_ev"] - br["group_net_debt"] + br["ethiopia_floor_adjustment"] - br["ethiopia_nci"] + br["associates"]
    assert group_way == pytest.approx(br["equity_value"], abs=1e-6)
    assert br["target_price"] == pytest.approx(br["equity_value"] / 40065.428)
    assert br["rating"] == ("BUY" if br["upside"] > 0.15 else "SELL" if br["upside"] < -0.10 else "HOLD")


def test_ethiopia_equity_floored_and_split(res):
    for e in res["ethiopia"].values():
        assert e["equity_100"] >= 0
        assert e["scom_share"] + e["nci"] == pytest.approx(e["equity_100"])
        assert e["scom_share"] == pytest.approx(e["equity_100"] * 0.5409)
    assert res["ethiopia_prices"]["bear"] <= res["ethiopia_prices"]["base"] <= res["ethiopia_prices"]["bull"]


def test_wacc_must_exceed_g(res):
    inp = res["inputs"]
    with pytest.raises(ValueError):
        model.kenya_dcf(inp, 0.05, 0.06)
    with pytest.raises(ValueError):
        model.kenya_dcf(inp, 0.06, 0.06)
    assert res["checks"]["wacc_above_g"]


def test_sensitivity_centre_is_base(res):
    s, tp = res["sensitivity"], res["bridge"]["target_price"]
    assert s["wacc_x_g"][2][2] == pytest.approx(tp, abs=1e-9)
    assert s["margin_x_wacc"][2][2] == pytest.approx(tp, abs=1e-9)
    # monotonic: higher WACC -> lower value; higher g -> higher value; higher margin -> higher value
    for row in s["wacc_x_g"]:
        assert row == sorted(row)
    for c in range(5):
        col = [s["wacc_x_g"][r][c] for r in range(5)]
        assert col == sorted(col, reverse=True)
        col = [s["margin_x_wacc"][r][c] for r in range(5)]
        assert col == sorted(col)


def test_guidance_and_consensus_sanity(res):
    c = res["checks"]
    assert c["kenya_ebit_in_guidance"] and c["ethiopia_ebit_in_guidance"] and c["group_ebit_in_guidance"]
    assert 64 <= c["group_capex_fy27_bn"] <= 70
    assert abs(c["model_fy27_eps"] / c["consensus_fy27_eps"] - 1) < 0.05


def test_comps_exclude_vodacom_from_medians(res):
    m = res["comps"]["peer_medians_ex_vodacom"]
    assert m["ev_ebitda"] == 5.45 and m["pe_forward"] == 11.77 and m["pe_trailing"] == 19.49


def test_deterministic():
    a = json.dumps(model.run(), sort_keys=True, default=str)
    b = json.dumps(model.run(copy.deepcopy(base_inputs())), sort_keys=True, default=str)
    assert a == b


# ---------------------------------------------------------------- Excel parity
@pytest.mark.skipif(not excel_check.excel_available(), reason="Microsoft Excel (COM) not available")
def test_excel_formulas_evaluate_to_python_values(tmp_path, res):
    path = tmp_path / "model.xlsx"
    checks = excel.build(path, res)
    out = excel_check.recalc_and_compare(path, checks, save=False)
    assert out["passed"], out["failures"][:10]
    h = out["headline"]
    assert round(h["headline.target_price"]["excel"], 2) == round(res["bridge"]["target_price"], 2)
    assert math.isclose(h["headline.wacc"]["excel"], res["wacc"]["wacc"], abs_tol=1e-12)
    assert math.isclose(h["headline.kenya_ev"]["excel"], res["kenya_dcf"]["ev"], rel_tol=1e-12)
