"""Build everything: results, charts, Excel model (+ Excel recalculation check), research note (+ PDF).

    python scripts/build_all.py                 # full build
    python scripts/build_all.py --no-office     # skip Excel/Word COM steps (non-Windows / CI)
    python scripts/build_all.py --demo PATH     # also export data for the live demo
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from scomval import charts, excel, excel_check, export, history, model, report  # noqa: E402


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--no-office", action="store_true", help="skip the Excel and Word COM steps")
    ap.add_argument("--demo", type=Path, default=None, help="path to the safaricom-valuation-demo project")
    args = ap.parse_args()

    out = ROOT / "outputs"
    figs = ROOT / "reports" / "figures"
    for d in (out, figs, ROOT / "models"):
        d.mkdir(parents=True, exist_ok=True)

    res = model.run()
    res["history"] = history.ratio_table()
    (out / "results.json").write_text(json.dumps(res, indent=1, sort_keys=True, default=str), encoding="utf-8")

    br, w = res["bridge"], res["wacc"]
    print(f"Target price KES {br['target_price']:.2f} | price {br['share_price']:.2f} | upside {br['upside'] * 100:+.1f}% | {br['rating']}")
    print(f"WACC {w['wacc'] * 100:.2f}% (Ke {w['ke'] * 100:.2f}%) | g {res['inputs']['terminal_growth'] * 100:.1f}% | Kenya EV KES {br['kenya_ev'] / 1000:,.1f}bn")
    print(f"DCF range {res['sensitivity']['dcf_range'][0]:.2f}-{res['sensitivity']['dcf_range'][1]:.2f} | comps {res['comps']['range'][0]:.2f}-{res['comps']['range'][1]:.2f}")

    chart_paths = {"football": charts.football_field(res, figs / "football_field.png"),
                   "kenya": charts.kenya_profile(res, figs / "kenya_profile.png")}

    xlsx = ROOT / "models" / "Safaricom_Valuation_Model.xlsx"
    checks = excel.build(xlsx, res)
    print(f"Excel model written: {xlsx.name} ({len(checks)} check-points)")
    if not args.no_office and excel_check.excel_available():
        cmp = excel_check.recalc_and_compare(xlsx, checks, save=True)
        (out / "excel_check.json").write_text(json.dumps({k: v for k, v in cmp.items()}, indent=1, default=str), encoding="utf-8")
        h = cmp["headline"]
        print(f"Excel recalculation: {cmp['compared']} cells compared, {len(cmp['failures'])} mismatches")
        for key in ("headline.target_price", "headline.wacc", "headline.kenya_ev"):
            print(f"  {key}: python {h[key]['python']:.6f}  excel {h[key]['excel']:.6f}")
        if not cmp["passed"]:
            print(json.dumps(cmp["failures"][:20], indent=1, default=str))
            return 1
    else:
        print("Excel recalculation check skipped")

    docx_path = ROOT / "reports" / "Safaricom_Equity_Research_Note.docx"
    report.build(res, docx_path, chart_paths)
    print(f"Research note written: {docx_path.name}")
    if not args.no_office:
        try:
            report.to_pdf(docx_path, docx_path.with_suffix(".pdf"))
            print("PDF exported with Word")
        except Exception as e:  # pragma: no cover
            print(f"PDF export skipped: {e}")

    if args.demo:
        info = export.export(res, args.demo)
        print(f"Demo data exported to {args.demo} ({info['cases']} parity cases)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
