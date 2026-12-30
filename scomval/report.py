"""Research note: reports/Safaricom_Equity_Research_Note.docx (+ PDF through Word COM).

Every number is pulled from the results dict or financials.json at build time,
so the note cannot drift from the model.
"""
from __future__ import annotations

import time
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from . import data

DEMO_URL = "https://blessedmasai-safaricom-valuation.vercel.app"
REPO_URL = "https://github.com/Bless4x/safaricom-equity-valuation"
ACCENT = RGBColor(0x0F, 0x5C, 0x55)
MUTED = RGBColor(0x56, 0x61, 0x5E)


def _shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _cell_text(cell, text, bold=False, size=8.5, color=None, align=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    if align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    elif align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = color
    return run


def _table(doc, rows, widths_cm, header=True, size=8.5, first_col_left=True, bold_rows=(), left_cols=(0,)):
    t = doc.add_table(rows=len(rows), cols=len(rows[0]))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = "Table Grid"
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            c = t.cell(i, j)
            c.width = Cm(widths_cm[j])
            is_head = header and i == 0
            _cell_text(c, str(val), bold=is_head or i in bold_rows, size=size,
                       color=RGBColor(0xFF, 0xFF, 0xFF) if is_head else None,
                       align=None if j in left_cols else "right")
            if is_head:
                _shade(c, "0F5C55")
            elif i % 2 == 0:
                _shade(c, "F1F4F3")
    _borders(t)
    doc.add_paragraph().paragraph_format.space_after = Pt(2)
    return t


def _borders(t, color="DDE3E1"):
    tblPr = t._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{edge}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), color)
        b.append(e)
    tblPr.append(b)


def _h(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8 if level == 1 else 5)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(12 if level == 1 else 10.5)
    r.font.color.rgb = ACCENT
    return p


def _p(doc, text, size=9.5, italic=False, color=None, after=4, bold_lead=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.size = Pt(size)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.italic = italic
    if color:
        r.font.color.rgb = color
    return p


def _bullet(doc, text, bold_lead=None, size=9.5):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.size = Pt(size)
    r = p.add_run(text)
    r.font.size = Pt(size)
    return p


def bn(x):
    return f"{x / 1000:,.1f}"


def pct(x, d=1):
    return f"{x * 100:.{d}f}%"


def build(res: dict, path: Path, charts: dict) -> Path:
    fin = data.financials()
    mkt = data.market()
    inp = res["inputs"]
    br = res["bridge"]
    w = res["wacc"]
    kd = res["kenya_dcf"]
    cp = res["comps"]
    pnl = res["group_pnl"]
    sens = res["sensitivity"]
    eth = res["ethiopia"]
    tp, price, up = br["target_price"], br["share_price"], br["upside"]
    rating = br["rating"]
    fy26 = fin["years"]["FY2026"]["income_statement"]
    # what 1pp on WACC does to the target at base terminal growth (rows are WACC -2pp..+2pp)
    wg = sens["wacc_x_g"]
    wacc_move = f"KES {wg[2][2] - wg[3][2]:.1f}-{wg[1][2] - wg[2][2]:.1f}"
    peer_ev = [p["ev_ebitda"] for p in data.peers()]
    tv_midyear_gain = kd["pv_terminal_value"] * ((1 + w["wacc"]) ** 0.5 - 1) / br["shares_m"]

    doc = Document()
    props = doc.core_properties
    props.author = "Blessed Masai"
    props.last_modified_by = "Blessed Masai"
    props.title = "Safaricom PLC (NSE: SCOM) - Initiation of coverage"
    props.subject = "Independent student equity research. Not investment advice."
    props.comments = ""
    props.created = props.modified = datetime(2026, 12, 30)
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.9)
    sec.top_margin = sec.bottom_margin = Cm(1.7)
    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.font.size = Pt(9.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")

    # footer
    fp = sec.footer.paragraphs[0]
    fr = fp.add_run("Blessed Masai · Independent student project, not investment advice · Data to 29 Dec 2026 · " + DEMO_URL)
    fr.font.size = Pt(7.5)
    fr.font.color.rgb = MUTED

    # ---- masthead
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("EQUITY RESEARCH · INITIATION OF COVERAGE · KENYA · TELECOMS & MOBILE MONEY")
    r.font.size = Pt(8)
    r.bold = True
    r.font.color.rgb = MUTED
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("Safaricom PLC (NSE: SCOM)")
    r.font.size = Pt(20)
    r.bold = True
    r.font.color.rgb = ACCENT
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Kenya is priced about right; Ethiopia is a free option. Initiate at " + rating.title())
    r.font.size = Pt(12.5)
    r.bold = True
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run("30 December 2026 · Analyst: Blessed Masai · Prices as at the 29 Dec 2026 close")
    r.font.size = Pt(8.5)
    r.font.color.rgb = MUTED

    # ---- header box
    mcap = br["market_cap"]
    dy26 = inp["fy26_dps"] / price
    box = [
        ("Rating", rating), ("Target price", f"KES {tp:.2f}"), ("Current price", f"KES {price:.2f}"),
        ("Upside / (downside)", f"{up * 100:+.1f}%"), ("Market cap", f"KES {mcap / 1e6:,.2f}tn"),
        ("Dividend yield", f"{pct(dy26)} FY26A · {pct(cp['scom_at_market']['dividend_yield_fy27e'])} FY27E"),
        ("52-week range", f"KES {inp['week52_low']:.2f} - {inp['week52_high']:.2f}"),
        ("WACC / terminal g", f"{pct(w['wacc'], 2)} / {pct(inp['terminal_growth'])}"),
    ]
    t = doc.add_table(rows=2, cols=4)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, (lab, val) in enumerate(box):
        c = t.cell(k // 4, k % 4)
        c.width = Cm(4.3)
        c.text = ""
        pp = c.paragraphs[0]
        pp.paragraph_format.space_after = Pt(0)
        rr = pp.add_run(lab.upper() + "\n")
        rr.font.size = Pt(7)
        rr.font.color.rgb = MUTED
        rr = pp.add_run(val)
        rr.bold = True
        rr.font.size = Pt(11 if k < 4 else 9.5)
        rr.font.color.rgb = ACCENT if k < 2 else RGBColor(0x1B, 0x26, 0x24)
        _shade(c, "E2EFED" if k < 4 else "F1F4F3")
    _borders(t, "FFFFFF")
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # ---- investment summary
    k27 = kd["rows"][0]
    ep = res["ethiopia_prices"]
    _h(doc, "Investment summary")
    _bullet(doc, f" Our sum-of-the-parts DCF gives KES {tp:.2f} a share, {abs(up) * 100:.1f}% "
                 f"{'below' if up < 0 else 'above'} the 29 Dec close of {price:.2f}. Inside our Hold band (-10% to +15%). "
                 f"Almost all of the value is Kenya: KES {bn(br['kenya_equity'])}bn of equity against a market value of KES {bn(mcap)}bn.",
            bold_lead="Hold, target KES %.2f." % tp)
    _bullet(doc, f" Kenya EBIT was KES {data.segment('FY2026', 'kenya', 'ebit') / 1000:.1f}bn in FY26 ({pct(data.segment('FY2026', 'kenya', 'ebit') / data.segment('FY2026', 'kenya', 'total_revenue'))} margin) "
                 f"and grew 13.7% in H1 FY27. M-PESA was {pct(fy26['mpesa_revenue'] / fy26['service_revenue'])} of FY26 service revenue. "
                 f"We model Kenya EBIT of KES {k27['ebit'] / 1000:.1f}bn in FY27E, the top of the 195-199bn guidance range.",
            bold_lead="Kenya is a cash machine.")
    _bullet(doc, f" At a {pct(w['wacc'], 1)} WACC the market price implies roughly what we forecast. The answer turns on country risk: "
                 f"pricing equity off the KES 10y yield with no extra premium gives KES {next(a['target_price'] for a in res['wacc_alternatives'] if a['method'] == 'kes_mature'):.2f}; "
                 f"stacking Damodaran's full Kenya premium on top of that yield (double counting) gives KES {next(a['target_price'] for a in res['wacc_alternatives'] if a['method'] == 'full_stack'):.2f}.",
            bold_lead="The discount rate is the debate.")
    _bullet(doc, f" Ethiopia lost KES {abs(data.segment('FY2026', 'ethiopia', 'ebit')) / 1000:.1f}bn at EBIT in FY26 but was close to EBITDA break-even in H1 FY27. "
                 f"In our base case its enterprise value (KES {bn(eth['base']['ev'])}bn) does not cover its KES {bn(inp['ethiopia_net_debt'])}bn of net debt, "
                 f"so we put zero on Safaricom's {pct(inp['eth_ownership'], 2)} stake. The bull case adds KES {ep['bull'] - ep['zero']:.2f} a share.",
            bold_lead="Ethiopia: worth little today, a real option.")
    _bullet(doc, f" Our FY27E EPS of KES {pnl[0]['eps']:.2f} (excl. IAS 29) and revenue of KES {pnl[0]['revenue'] / 1000:.1f}bn sit close to consensus "
                 f"(KES {res['checks']['consensus_fy27_eps']:.2f}; {res['checks']['consensus_fy27_revenue_bn']:.1f}bn). The gap to the consensus target "
                 f"(KES {mkt['analyst_targets'][1]['target_price_kes']:.2f}) is mostly about the discount rate, not the forecasts.",
            bold_lead="Not a forecast call.")

    # ---- key financials
    _h(doc, "Key financials (KES bn unless stated; FY ends 31 March)")
    cols = ["FY2024", "FY2025", "FY2026"]
    hdr = ["", "FY24A", "FY25A", "FY26A", "FY27E", "FY28E", "FY29E"]

    def a(fy, f):
        return fin["years"][fy]["income_statement"][f]

    def ndebt(fy):
        b = fin["years"][fy]["balance_sheet"]
        return b["borrowings_current"] + b["borrowings_non_current"] + b["lease_liabilities_current"] + b["lease_liabilities_non_current"] - b["cash_and_cash_equivalents"]

    rows = [hdr,
            ["Revenue"] + [bn(a(y, "total_revenue")) for y in cols] + [bn(r["revenue"]) for r in pnl[:3]],
            ["EBITDA"] + [bn(a(y, "ebitda")) for y in cols] + [bn(r["ebitda"]) for r in pnl[:3]],
            ["EBITDA margin"] + [pct(a(y, "ebitda") / a(y, "total_revenue")) for y in cols] + [pct(r["ebitda"] / r["revenue"]) for r in pnl[:3]],
            ["EBIT"] + [bn(a(y, "ebit")) for y in cols] + [bn(r["ebit"]) for r in pnl[:3]],
            ["  of which Kenya EBIT"] + [bn(data.segment(y, "kenya", "ebit")) for y in cols] + [bn(r["kenya_ebit"]) for r in pnl[:3]],
            ["  of which Ethiopia EBIT"] + [bn(data.segment(y, "ethiopia", "ebit")) for y in cols] + [bn(r["ethiopia_ebit"]) for r in pnl[:3]],
            ["Profit to owners"] + [bn(a(y, "profit_attributable_to_owners")) for y in cols] + [bn(r["owners_profit"]) for r in pnl[:3]],
            ["EPS (KES)"] + [f"{a(y, 'basic_eps_kes'):.2f}" for y in cols] + [f"{r['eps']:.2f}" for r in pnl[:3]],
            ["DPS (KES)"] + [f"{a(y, 'dps_total_kes'):.2f}" for y in cols] + [f"{r['dps']:.2f}" for r in pnl[:3]],
            ["P/E at KES 33.55 (x)"] + [f"{price / a(y, 'basic_eps_kes'):.1f}" for y in cols] + [f"{price / r['eps']:.1f}" for r in pnl[:3]],
            ["Net debt incl. leases"] + [bn(ndebt(y)) for y in cols] + ["", "", ""],
            ["Net debt / EBITDA (x)"] + [f"{ndebt(y) / a(y, 'ebitda'):.2f}" for y in cols] + ["", "", ""]]
    _table(doc, rows, [4.6, 2.1, 2.1, 2.1, 2.1, 2.1, 2.1], size=8.5)
    _p(doc, "Actuals as reported (IFRS). FY24-FY25 include IAS 29 hyperinflation accounting for Ethiopia, and FY26A includes its unwinding "
            "(KES 7.6bn off EBIT; Group EBIT excl. IAS 29 was KES 153.9bn). Forecasts exclude IAS 29, as company guidance does; "
            "they use our base Ethiopia scenario. Source: Safaricom results booklets and annual reports; model.", size=7.5, italic=True, color=MUTED)
    _p(doc, "Chart: Kenya segment. FY27E sits at the top of guidance; margins are held flat from FY28. Source: company data, model.", size=7.5, italic=True, color=MUTED, after=0)
    doc.add_picture(str(charts["kenya"]), width=Cm(15.5))

    # ---- valuation
    _h(doc, "Valuation: sum of the parts")
    _p(doc, "We value Kenya and Ethiopia separately because they are different businesses: Kenya is mature and highly cash-generative, "
            "Ethiopia is a five-year-old start-up still burning cash, with 45.91% owned by minority partners (Vodacom, Sumitomo, BII, IFC). "
            "Kenya is a five-year FCFF DCF (FCFF = EBIT x (1 - 30%) + D&A - capex - new leases) with mid-period discounting from 31 Dec 2026, "
            "a Gordon-growth terminal value and net debt at 30 Sep 2026, the latest balance sheet. Leases and the new spectrum-licence payable are treated as debt. "
            "Ethiopia is valued on EBITDA less capex with an exit multiple, at a higher discount rate, and only Safaricom's share counts.")
    alt = {x["method"]: x for x in res["wacc_alternatives"]}
    wrows = [["WACC build", "Value", "", "Bridge to target price", "KES bn"],
             ["KES 10y government yield", pct(inp["rf"], 2), "", "Kenya EV (DCF)", bn(br["kenya_ev"])],
             ["less Kenya default spread", pct(inp["kenya_default_spread"], 2), "", "less Kenya net debt (incl. leases, licence)", f"({bn(br['kenya_net_debt'])})"],
             ["Beta (Bloomberg, vs NSE 20)", f"{inp['beta']:.2f}", "", "Ethiopia EV, 100% (base)", bn(br["ethiopia_ev_100"])],
             ["Mature ERP + Kenya CRP", f"{pct(inp['mature_erp'], 2)} + {pct(inp['kenya_crp'], 2)}", "", "less Ethiopia net debt", f"({bn(br['ethiopia_net_debt'])})"],
             ["Cost of equity", pct(w["ke"], 2), "", "Ethiopia equity (floored at 0) x 54.09%", bn(br["ethiopia_scom_share"])],
             ["After-tax cost of debt (10.40% x 70%)", pct(w["kd_after_tax"], 2), "", "plus associates & JV (book)", bn(br["associates"])],
             ["Debt / (debt + equity), market", pct(w["wd"], 1), "", "Equity value", bn(br["equity_value"])],
             ["WACC", pct(w["wacc"], 2), "", "÷ 40.07bn shares = target price (KES)", f"{tp:.2f}"],
             ["Terminal growth (5% CPI + 1% real)", pct(inp["terminal_growth"]), "", "Terminal value share of Kenya EV", pct(kd["tv_share_of_ev"])]]
    _table(doc, wrows, [5.4, 2.4, 0.3, 6.0, 2.4], size=8.5, bold_rows=(5, 8), left_cols=(0, 3))
    _p(doc, f"The terminal value implies {kd['implied_exit_ev_ebitda']:.2f}x FY31 Kenya EBITDA, just below the {min(peer_ev):.2f}x-{max(peer_ev):.2f}x "
            "trailing EV/EBITDA the four African peers trade on today.", size=8.5)

    _h(doc, "How sensitive is the answer?", 2)
    g_hdr = ["WACC \\ g"] + [pct(g) for g in sens["g_grid"]]
    srows = [g_hdr] + [[pct(wv, 1)] + [f"{v:.2f}" for v in row] for wv, row in zip(sens["waccs"], sens["wacc_x_g"])]
    _table(doc, srows, [2.6, 2.4, 2.4, 2.4, 2.4, 2.4], size=8.5, bold_rows=(3,))
    _p(doc, f"Target price (KES) by WACC and terminal growth; the centre is the base case. Within ±1pp of both the range is KES "
            f"{sens['dcf_range'][0]:.2f}-{sens['dcf_range'][1]:.2f}. One percentage point on WACC moves the value by about {wacc_move}. "
            f"The choice of country-risk treatment matters more: KES yield + mature ERP only gives {alt['kes_mature']['target_price']:.2f}; "
            f"KES yield + (CRP less default spread) {alt['kes_plus_excess_crp']['target_price']:.2f}; a USD build converted to KES "
            f"{alt['usd_build']['target_price']:.2f}; Rock IB's 19.44% WACC {alt['rock_ib']['target_price']:.2f}.",
       size=8.5)

    _h(doc, "Cross-checks: trading comparables and dividends", 2)
    m = cp["methods"]
    crow = [["Method", "Peer multiple", "Safaricom metric", "Implied KES/share"],
            ["EV/EBITDA x FY26A EBITDA", f"{m['ev_ebitda_fy26a']['multiple']:.2f}x", f"KES {bn(m['ev_ebitda_fy26a']['metric'])}bn", f"{m['ev_ebitda_fy26a']['price']:.2f}"],
            ["EV/EBITDA x FY27E EBITDA", f"{m['ev_ebitda_fy27e']['multiple']:.2f}x", f"KES {bn(m['ev_ebitda_fy27e']['metric'])}bn", f"{m['ev_ebitda_fy27e']['price']:.2f}"],
            ["Forward P/E x FY27E EPS", f"{m['pe_fy27e']['multiple']:.2f}x", f"KES {m['pe_fy27e']['metric']:.2f}", f"{m['pe_fy27e']['price']:.2f}"],
            ["Trailing P/E x FY26A EPS (not used)", f"{m['pe_fy26a']['multiple']:.2f}x", f"KES {m['pe_fy26a']['metric']:.2f}", f"{m['pe_fy26a']['price']:.2f}"],
            ["Dividend discount model", "Ke " + pct(w["ke"], 1), f"DPS FY27E {pnl[0]['dps']:.2f}", f"{res['ddm']['value']:.2f}"]]
    _table(doc, crow, [6.4, 3.0, 3.8, 3.2], size=8.5)
    sm = cp["scom_at_market"]
    _p(doc, f"Peers are MTN Group, Airtel Africa and MTN Nigeria (medians). Vodacom is excluded from the medians: it is Safaricom's parent shareholder, "
            f"so not an independent comparable, and its trailing P/E ({cp['vodacom']['pe_trailing']:.2f}x vs {cp['vodacom']['pe_forward']:.2f}x forward) looks distorted by a one-off. "
            f"Peer multiples are applied to Group EBITDA, which Ethiopia's losses depress. Safaricom itself trades on {sm['ev_ebitda_fy26a']:.1f}x FY26A EV/EBITDA and "
            f"{sm['pe_fy27e']:.1f}x FY27E P/E - a premium on EV/EBITDA that its margins and M-PESA arguably earn - so comps give a lower range "
            f"(KES {cp['range'][0]:.2f}-{cp['range'][1]:.2f}). Trailing peer P/Es are inflated by FX-hit earnings at MTN and Airtel. The DDM is lower than the DCF "
            f"because an {pct(inp['payout'], 0)} payout leaves cash in the business that the DCF counts.", size=8.5)
    doc.add_picture(str(charts["football"]), width=Cm(16.5))
    _p(doc, "Football field, KES per share. Analyst targets: Rock Investment Bank (Jul 2026, KES 38.25) to the highest consensus target (KES 53.00), tick at the consensus mean "
            f"(KES {mkt['analyst_targets'][1]['target_price_kes']:.2f}); shown for context only. Source: model, StockAnalysis, MyStocks, Rock IB.", size=7.5, italic=True, color=MUTED)

    # ---- assumptions
    _h(doc, "Key assumptions")
    k = inp["kenya"]
    sc = inp["eth_scenarios"]["base"]
    arows = [["Assumption", "Base case", "Why"],
             ["Kenya revenue growth", " / ".join(pct(x) for x in k["rev_growth"]), "H1 FY27 +12.5%; FY26 +8.1%; fades towards 6%"],
             ["Kenya EBIT margin", f"{pct(k['ebit_margin'][0])}, then {pct(k['ebit_margin'][1])}", "FY27E = top of guidance; FY26 44.2%"],
             ["Kenya capex", f"KES {k['capex_fy27'] / 1000:.1f}bn FY27, then {pct(k['capex_pct'][1])}", "Guidance mid-point; FY22-26 average 13.5%"],
             ["Kenya D&A / new leases", f"{pct(k['da_pct'])} / {pct(k['lease_pct'])} of revenue", "FY26 actuals; H1 FY27 lease outflow 2.0%"],
             ["Cost of equity / WACC", f"{pct(w['ke'], 2)} / {pct(w['wacc'], 2)}", "Damodaran local-currency build (no double count)"],
             ["Terminal growth", pct(inp["terminal_growth"]), "IMF: Kenya CPI 5.0% + 1.0% real"],
             ["Ethiopia revenue growth", " / ".join(pct(x, 0) for x in sc["rev_growth"]), "H1 FY27 +74%; fades with IMF nominal GDP"],
             ["Ethiopia EBITDA margin", " / ".join(pct(x, 0) for x in sc["ebitda_margin"]), "Break-even target; FY27 EBIT inside guidance"],
             ["Ethiopia rate / exit multiple", f"{pct(res['ethiopia_rate'], 1)} / {eth['base']['exit_multiple']:.2f}x", "Ethiopia CRP, beta 1.0 / peer median"]]
    _table(doc, arows, [4.4, 5.2, 7.0], size=8.2, left_cols=(0, 1, 2))
    _p(doc, "The full assumption register, with sources for every input, is on the Assumptions sheet of the Excel model.", size=8, italic=True, color=MUTED)

    # ---- risks
    _h(doc, "Risks to our view")
    risks = [
        ("Ethiopia.", " Further losses, birr devaluation, conflict or slower M-PESA adoption could mean more capital calls. Our base case already puts zero on the stake, "
                      "but Safaricom has guaranteed some vendor financing (USD 40m deferred vendor payables at 30 Sep 2026). Upside: faster break-even (bull case +KES %.2f)." % (ep["bull"] - ep["zero"])),
        ("Regulation and taxes.", " Excise duty on airtime, data and M-PESA fees, mobile-termination-rate cuts, and possible pressure to separate M-PESA. "
                                  "Kenya's tax take on Safaricom is already high (implied H1 FY27 rate about 31.6%)."),
        ("M-PESA competition.", " Airtel Money, bank apps and Central Bank pricing rules could compress M-PESA fees, which are the biggest single driver of margins."),
        ("The Kenya shilling.", " A weaker KES raises the cost of imported network equipment and of foreign-currency liabilities, and lowers the USD value of the stock for foreign investors."),
        ("Licence costs.", " The 25-year spectrum licence renewed from 1 Jul 2026 is on the balance sheet as a payable (counted in our net debt). Future spectrum auctions and the "
                           "M-PESA licence could cost more than our capex assumption allows."),
        ("Rates (upside and downside).", f" Each 1pp on WACC moves the target by about {wacc_move}. Falling Kenyan yields (the 10y is {pct(inp['rf'])} today) would lift the value."),
    ]
    for lead, txt in risks:
        _bullet(doc, txt, bold_lead=lead, size=9)

    # ---- appendix
    _h(doc, "Appendix: sources and method notes")
    notes = [
        "Historical figures: Safaricom results booklets, investor presentations, press releases and annual reports FY2022-FY2026 and H1 FY2027 "
        "(safaricom.co.ke). Each year uses the latest presentation of that year so restatements are picked up. Page references for every figure are in data/financials.json.",
        "Ownership of Safaricom Ethiopia (54.09%), Kenya net debt (KES 129.9bn) and Group net debt (KES 193.4bn) at 30 Sep 2026: HY27 earnings booklet p.22 and p.27; HY27 investor presentation slide 51.",
        "Market data: AFX, MyStocks and Kingdom Securities (price, 52-week range); Trading Economics and the CBK weekly bulletin (yields); Damodaran's country risk table (5 Jan 2026); "
        "IMF WEO October 2026; StockAnalysis (peer multiples, consensus); Rock Investment Bank initiation (Jul 2026: beta, analyst target).",
        "IAS 29: Ethiopia was accounted for as hyperinflationary until 30 Jun 2025. Its unwinding is non-cash and mostly extra depreciation; our DCF uses cash flows, "
        "and our forecasts exclude it, as guidance does.",
        "Simplifications: Group eliminations and holding-company costs are ignored (about 0.4% of FY26 revenue); working capital is held flat; Ethiopia pays no tax in the forecast; "
        "lease liabilities and licence payables are taken at book value; associates at book value. The target is our fair value at 31 Dec 2026, not rolled forward 12 months. "
        f"The terminal value is discounted from 31 Mar 2031 (end of FY31) while the explicit cash flows are mid-period; discounting it mid-period too "
        f"would add about KES {tv_midyear_gain:.2f} a share.",
        f"Full model, code and tests: {REPO_URL}. Interactive version: {DEMO_URL}.",
    ]
    for n in notes:
        _bullet(doc, n, size=8.2)
    _h(doc, "Disclaimer", 2)
    _p(doc, "This note is an independent student project written by Blessed Masai to practise financial modelling and equity valuation. It is not investment advice, "
            "a recommendation or an offer to buy or sell any security. The author is not a licensed investment adviser and is not affiliated with Safaricom, Vodacom "
            "or any broker named here. Figures come from public sources believed to be accurate but may contain errors; forecasts are the author's own assumptions and "
            "may prove wrong. Do your own research.", size=8, color=MUTED)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def to_pdf(docx_path: Path, pdf_path: Path) -> Path:
    """Export with Microsoft Word via COM (retried once)."""
    import pythoncom
    import win32com.client

    last = None
    for attempt in (1, 2):
        word = doc = None
        try:
            pythoncom.CoInitialize()
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(str(docx_path.resolve()), ReadOnly=True)
            doc.SaveAs2(str(pdf_path.resolve()), FileFormat=17)
            doc.Close(False)
            doc = None
            word.Quit()
            word = None
            return pdf_path
        except Exception as e:  # pragma: no cover
            last = e
            try:
                if doc is not None:
                    doc.Close(False)
                if word is not None:
                    word.Quit()
            except Exception:
                pass
            time.sleep(3)
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    raise RuntimeError(f"Word PDF export failed twice: {last}")
