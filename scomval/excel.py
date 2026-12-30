"""Build models/Safaricom_Valuation_Model.xlsx with live formulas.

Hard-coded inputs are blue; every other number is a formula, so changing a
blue cell on the Assumptions sheet moves the target price. Key scalars are
Excel defined names (WACC, TermGrowth, TargetPrice, ...) so formulas read
like the Python engine.

`build(path, results)` returns a dict of check-points
{key: (sheet, cell, python_value)} that excel_check.py compares after Excel
has recalculated the workbook.
"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from . import data
from .assumptions import FORECAST_YEARS, assumption_rows
from .history import RATIO_LABELS, ratio_table
from .model import KE_METHODS, WACC_STEPS

BLUE = Font(name="Calibri", size=10, color="0000FF")
BLACK = Font(name="Calibri", size=10, color="000000")
BOLD = Font(name="Calibri", size=10, bold=True)
TITLE = Font(name="Calibri", size=14, bold=True, color="0F5C55")
SUB = Font(name="Calibri", size=10, italic=True, color="56615E")
WHITE_BOLD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="0F5C55")
SECTION_FILL = PatternFill("solid", fgColor="E2EFED")
INPUT_FILL = PatternFill("solid", fgColor="FFF8E1")
KEY_FILL = PatternFill("solid", fgColor="FDF1D8")
THIN = Side(style="thin", color="B0B8B6")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)

KESM = '#,##0.0;(#,##0.0);"-"'
KES = '#,##0.00;(#,##0.00)'
PCT = '0.0%;(0.0%)'
PCT2 = '0.00%;(0.00%)'
MULT = '0.00"x"'
YRS = '0.00'

YCOLS = ["C", "D", "E", "F", "G"]          # FY2027..FY2031 on forecast sheets
HCOLS = ["B", "C", "D", "E", "F"]          # FY2022..FY2026 on Historicals / Ratios
H1COL = "G"                                # H1 FY2027 on Historicals


class Book:
    def __init__(self):
        self.wb = Workbook()
        self.wb.properties.creator = "Blessed Masai"
        self.wb.properties.lastModifiedBy = "Blessed Masai"
        self.wb.properties.title = "Safaricom PLC valuation model"
        self.checks: dict[str, tuple[str, str, object]] = {}

    def sheet(self, title: str):
        if len(self.wb.sheetnames) == 1 and self.wb.active.title == "Sheet":
            ws = self.wb.active
            ws.title = title
        else:
            ws = self.wb.create_sheet(title)
        ws.sheet_view.showGridLines = False
        return ws

    def name(self, nm: str, ws, cell: str):
        col = "".join(c for c in cell if c.isalpha())
        row = "".join(c for c in cell if c.isdigit())
        self.wb.defined_names[nm] = DefinedName(nm, attr_text=f"'{ws.title}'!${col}${row}")

    def check(self, key: str, ws, cell: str, value):
        self.checks[key] = (ws.title, cell, value)


def put(ws, cell, value, fmt=None, font=None, fill=None, bold=False, align=None):
    c = ws[cell]
    c.value = value
    if fmt:
        c.number_format = fmt
    if font is not None:
        c.font = font
    elif bold:
        c.font = BOLD
    if fill is not None:
        c.fill = fill
    if align:
        c.alignment = Alignment(horizontal=align)
    return c


def inp(ws, cell, value, fmt=None):
    """A hard-coded input: blue."""
    return put(ws, cell, value, fmt, font=BLUE, fill=INPUT_FILL)


def fx(ws, cell, formula, fmt=None, bold=False, fill=None):
    """A formula: black."""
    return put(ws, cell, formula, fmt, font=BOLD if bold else BLACK, fill=fill)


def header(ws, row, labels, start_col=1):
    for j, lab in enumerate(labels):
        c = ws.cell(row=row, column=start_col + j, value=lab)
        c.font = WHITE_BOLD
        c.fill = HEAD_FILL
        c.alignment = Alignment(horizontal="center" if j else "left", wrap_text=True)


def section(ws, row, text, ncols=8):
    for j in range(1, ncols + 1):
        ws.cell(row=row, column=j).fill = SECTION_FILL
    ws.cell(row=row, column=1, value=text).font = BOLD


def title(ws, text, subtitle=None):
    ws["A1"].value = text
    ws["A1"].font = TITLE
    if subtitle:
        ws["A2"].value = subtitle
        ws["A2"].font = SUB


def widths(ws, spec: dict):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


# ---------------------------------------------------------------------------
HIST_FIELDS = [
    ("income_statement", [
        ("total_revenue", "Total revenue"), ("service_revenue", "Service revenue"), ("mpesa_revenue", "M-PESA revenue"),
        ("voice_revenue", "Voice revenue"), ("messaging_sms_revenue", "Messaging (SMS) revenue"),
        ("mobile_data_revenue", "Mobile data revenue"), ("mobile_incoming_revenue", "Mobile incoming revenue"),
        ("other_mobile_service_revenue", "Other mobile service revenue"), ("fixed_revenue", "Fixed service (& IoT from FY25) revenue"),
        ("handset_and_other_revenue", "Handset & other revenue"), ("other_income", "Other income"),
        ("direct_costs", "Direct costs"), ("expected_credit_losses", "Expected credit losses"),
        ("other_operating_expenses", "Other operating expenses"), ("ebitda", "EBITDA"),
        ("depreciation_amortisation", "Depreciation, impairment & amortisation"), ("ebit", "EBIT"),
        ("finance_income", "Finance income"), ("finance_costs", "Finance costs"), ("net_finance_cost", "Net finance cost"),
        ("share_of_associates_jv", "Share of associates & JV"), ("fair_value_investment_property", "Fair value gain on investment property"),
        ("hyperinflation_monetary_gain", "Hyperinflation monetary gain (IAS 29)"), ("profit_before_tax", "Profit before tax"),
        ("income_tax", "Income tax"), ("profit_after_tax", "Profit after tax"),
        ("profit_attributable_to_owners", "Profit attributable to owners"), ("non_controlling_interest", "Non-controlling interest"),
        ("basic_eps_kes", "Basic EPS (KES)"), ("dps_interim_kes", "DPS interim (KES)"), ("dps_final_kes", "DPS final (KES)"),
        ("dps_total_kes", "DPS total (KES)"),
    ]),
    ("balance_sheet", [
        ("ppe", "Property, plant & equipment"), ("intangible_assets", "Intangible assets"),
        ("indefeasible_rights_of_use", "Indefeasible rights of use"), ("right_of_use_assets", "Right-of-use assets"),
        ("investments_in_associates_jv", "Investments in associates & JV"), ("inventories", "Inventories"),
        ("trade_and_other_receivables", "Trade & other receivables"), ("cash_and_cash_equivalents", "Cash & cash equivalents"),
        ("borrowings_current", "Borrowings - current"), ("borrowings_non_current", "Borrowings - non-current"),
        ("lease_liabilities_current", "Lease liabilities - current"), ("lease_liabilities_non_current", "Lease liabilities - non-current"),
        ("trade_and_other_payables_current", "Payables & accruals - current"), ("trade_and_other_payables_non_current", "Payables & accruals - non-current"),
        ("equity_attributable_to_owners", "Equity attributable to owners"), ("non_controlling_interests", "Non-controlling interests"),
        ("total_equity", "Total equity"), ("total_liabilities", "Total liabilities"), ("total_assets", "Total assets"),
    ]),
    ("cash_flow", [
        ("net_cash_from_operating_activities", "Net cash from operating activities"), ("purchase_of_ppe", "Purchase of PPE"),
        ("purchase_of_intangibles", "Purchase of intangibles"), ("purchase_of_irus", "Purchase of IRUs"),
        ("capex_cash_total", "Capex (cash, total)"), ("dividends_paid", "Dividends paid"),
        ("lease_payments_principal", "Lease payments - principal"), ("lease_payments_interest", "Lease payments - interest"),
        ("lease_payments_total", "Lease payments - total"), ("interest_paid_on_borrowings", "Interest paid on borrowings"),
    ]),
]
SEG_FIELDS = [("kenya", ["total_revenue", "service_revenue", "ebitda", "ebit", "capex"]),
              ("ethiopia", ["total_revenue", "service_revenue", "ebitda", "ebit", "capex"]),
              ("group", ["capex"])]


def build_historicals(bk: Book):
    ws = bk.sheet("Historicals")
    title(ws, "Historical financials - Safaricom Group (KES m)",
          "As reported (IFRS), latest restated presentation. Blue = typed from the source documents (see Sources). Costs negative as printed.")
    years = data.HIST_YEARS + [data.H1]
    header(ws, 4, ["KES m", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "H1 FY2027", "Source (FY2026 / H1 FY2027)"])
    rows = {}
    r = 5
    for st, fields in HIST_FIELDS:
        section(ws, r, st.replace("_", " ").title())
        r += 1
        for f, lab in fields:
            put(ws, f"A{r}", lab)
            for col, fy in zip(HCOLS + [H1COL], years):
                v = data.financials()["years"][fy][st].get(f)
                if v is not None:
                    fmt = KES if f.endswith("_kes") else KESM
                    inp(ws, f"{col}{r}", v, fmt)
                    bk.check(f"hist.{fy}.{st}.{f}", ws, f"{col}{r}", v)
            put(ws, f"H{r}", f"{data.source_of('FY2026', st, f)} / {data.source_of(data.H1, st, f)}".strip(" /"), font=SUB)
            rows[(st, f)] = r
            r += 1
        r += 1
    section(ws, r, "Segments (management basis; capex = capital additions excl. IAS 29)")
    r += 1
    for seg, fields in SEG_FIELDS:
        for f in fields:
            put(ws, f"A{r}", f"{seg.title()} - {f.replace('_', ' ')}")
            for col, fy in zip(HCOLS + [H1COL], years):
                v = data.segment(fy, seg, f)
                if v is not None:
                    inp(ws, f"{col}{r}", v, KESM)
                    bk.check(f"hist.{fy}.segments.{seg}.{f}", ws, f"{col}{r}", v)
            put(ws, f"H{r}", data.financials()["field_sources"].get(f"FY2026.segments.{seg}.{f}", ""), font=SUB)
            rows[("seg", seg, f)] = r
            r += 1
    r += 1
    put(ws, f"A{r}", "Shares in issue (m)")
    for col, fy in zip(HCOLS, data.HIST_YEARS):
        inp(ws, f"{col}{r}", data.item(fy, "other", "shares_in_issue") / 1e6, '#,##0.000')
    rows["shares"] = r
    widths(ws, {"A": 44, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 46})
    ws.freeze_panes = "B5"
    return ws, rows


def build_ratios(bk: Book, hrows: dict, res: dict):
    ws = bk.sheet("Ratios")
    title(ws, "Historical ratio analysis FY2022-FY2026 (Group)",
          "All formulas, reading the Historicals sheet. Closing balances; ROIC uses the 30% statutory tax rate.")
    header(ws, 4, ["Ratio", "FY2022", "FY2023", "FY2024", "FY2025", "FY2026", "", "Definition"])
    H = "Historicals!"

    def ref(key, col):
        return f"{H}{col}{hrows[key]}"

    def is_(f):
        return ("income_statement", f)

    def bs(f):
        return ("balance_sheet", f)

    def cf(f):
        return ("cash_flow", f)

    defs = {
        "revenue_growth": (lambda c, p: f"={ref(is_('total_revenue'), c)}/{ref(is_('total_revenue'), p)}-1" if p else None, PCT,
                           "Total revenue / prior year - 1"),
        "ebitda_margin": (lambda c, p: f"={ref(is_('ebitda'), c)}/{ref(is_('total_revenue'), c)}", PCT, "EBITDA / total revenue"),
        "ebit_margin": (lambda c, p: f"={ref(is_('ebit'), c)}/{ref(is_('total_revenue'), c)}", PCT, "EBIT / total revenue"),
        "mpesa_share_of_service_revenue": (lambda c, p: f"={ref(is_('mpesa_revenue'), c)}/{ref(is_('service_revenue'), c)}", PCT,
                                           "M-PESA revenue / service revenue"),
        "roe": (lambda c, p: f"={ref(is_('profit_attributable_to_owners'), c)}/{ref(bs('equity_attributable_to_owners'), c)}", PCT,
                "Owners' profit / closing owners' equity"),
        "roic": (lambda c, p: f"={ref(is_('ebit'), c)}*(1-0.3)/({ref(bs('total_equity'), c)}+{ref(bs('borrowings_current'), c)}+{ref(bs('borrowings_non_current'), c)}"
                              f"+{ref(bs('lease_liabilities_current'), c)}+{ref(bs('lease_liabilities_non_current'), c)}-{ref(bs('cash_and_cash_equivalents'), c)})",
                 PCT, "EBIT x (1-30%) / (total equity + borrowings + leases - cash)"),
        "capex_to_revenue_mgmt": (lambda c, p: f"={H}{c}{hrows[('seg', 'group', 'capex')]}/{ref(is_('total_revenue'), c)}", PCT,
                                  "Management capex / total revenue"),
        "capex_to_revenue_cash": (lambda c, p: f"=-{ref(cf('capex_cash_total'), c)}/{ref(is_('total_revenue'), c)}", PCT,
                                  "Cash capex (PPE + intangibles + IRUs) / revenue; FY22 includes the Ethiopia licence"),
        "cash_conversion_ocf_to_ebitda": (lambda c, p: f"={ref(cf('net_cash_from_operating_activities'), c)}/{ref(is_('ebitda'), c)}", PCT,
                                          "Net cash from operating activities / EBITDA"),
        "opfcf_conversion": (lambda c, p: f"=({ref(is_('ebitda'), c)}-{H}{c}{hrows[('seg', 'group', 'capex')]})/{ref(is_('ebitda'), c)}", PCT,
                             "(EBITDA - management capex) / EBITDA"),
        "net_debt_incl_leases": (lambda c, p: f"={ref(bs('borrowings_current'), c)}+{ref(bs('borrowings_non_current'), c)}+{ref(bs('lease_liabilities_current'), c)}"
                                              f"+{ref(bs('lease_liabilities_non_current'), c)}-{ref(bs('cash_and_cash_equivalents'), c)}", KESM,
                                 "Borrowings + lease liabilities - cash"),
        "net_debt_excl_leases": (lambda c, p: f"={ref(bs('borrowings_current'), c)}+{ref(bs('borrowings_non_current'), c)}-{ref(bs('cash_and_cash_equivalents'), c)}",
                                 KESM, "Borrowings - cash"),
        "net_debt_to_ebitda": (lambda c, p: f"={c}{{nd}}/{ref(is_('ebitda'), c)}", MULT, "Net debt incl. leases / EBITDA"),
        "payout_ratio": (lambda c, p: f"={ref(is_('dps_total_kes'), c)}/{ref(is_('basic_eps_kes'), c)}", PCT, "Total DPS / basic EPS"),
        "dividend_cover": (lambda c, p: f"={ref(is_('basic_eps_kes'), c)}/{ref(is_('dps_total_kes'), c)}", MULT, "Basic EPS / total DPS"),
        "kenya_ebit_margin": (lambda c, p: f"={H}{c}{hrows[('seg', 'kenya', 'ebit')]}/{H}{c}{hrows[('seg', 'kenya', 'total_revenue')]}", PCT,
                              "Kenya segment EBIT / Kenya revenue"),
        "kenya_capex_to_revenue": (lambda c, p: f"={H}{c}{hrows[('seg', 'kenya', 'capex')]}/{H}{c}{hrows[('seg', 'kenya', 'total_revenue')]}", PCT,
                                   "Kenya capex / Kenya revenue"),
        "kenya_da_to_revenue": (lambda c, p: f"=({H}{c}{hrows[('seg', 'kenya', 'ebitda')]}-{H}{c}{hrows[('seg', 'kenya', 'ebit')]})/{H}{c}{hrows[('seg', 'kenya', 'total_revenue')]}",
                                PCT, "(Kenya EBITDA - EBIT) / Kenya revenue"),
    }
    rt = ratio_table()
    r = 5
    nd_row = None
    for key, (fn, fmt, d) in defs.items():
        put(ws, f"A{r}", RATIO_LABELS[key])
        if key == "net_debt_incl_leases":
            nd_row = r
        for j, c in enumerate(HCOLS):
            p = HCOLS[j - 1] if j > 0 else None
            f = fn(c, p)
            if f is None:
                put(ws, f"{c}{r}", "n/a", align="right", font=SUB)
                continue
            f = f.replace("{nd}", str(nd_row))
            fx(ws, f"{c}{r}", f, fmt)
            bk.check(f"ratio.{data.HIST_YEARS[j]}.{key}", ws, f"{c}{r}", rt[data.HIST_YEARS[j]][key])
        put(ws, f"H{r}", d, font=SUB)
        r += 1

    r += 1
    section(ws, r, "Reconciliation checks (should all be zero)")
    r += 1
    checks = [
        ("Revenue + direct costs + ECL + opex - EBITDA",
         lambda c: f"={ref(is_('total_revenue'), c)}+{ref(is_('direct_costs'), c)}+{ref(is_('expected_credit_losses'), c)}+{ref(is_('other_operating_expenses'), c)}-{ref(is_('ebitda'), c)}"),
        ("EBITDA + D&A - EBIT", lambda c: f"={ref(is_('ebitda'), c)}+{ref(is_('depreciation_amortisation'), c)}-{ref(is_('ebit'), c)}"),
        ("PBT + tax - PAT", lambda c: f"={ref(is_('profit_before_tax'), c)}+{ref(is_('income_tax'), c)}-{ref(is_('profit_after_tax'), c)}"),
        ("Owners + NCI - PAT", lambda c: f"={ref(is_('profit_attributable_to_owners'), c)}+{ref(is_('non_controlling_interest'), c)}-{ref(is_('profit_after_tax'), c)}"),
        ("Total equity + liabilities - assets", lambda c: f"={ref(bs('total_equity'), c)}+{ref(bs('total_liabilities'), c)}-{ref(bs('total_assets'), c)}"),
        ("Owners' equity + NCI - total equity", lambda c: f"={ref(bs('equity_attributable_to_owners'), c)}+{ref(bs('non_controlling_interests'), c)}-{ref(bs('total_equity'), c)}"),
    ]
    for lab, fn in checks:
        put(ws, f"A{r}", lab)
        for c in HCOLS:
            fx(ws, f"{c}{r}", f"=ROUND({fn(c)[1:]},1)", KESM)
        r += 1
    widths(ws, {"A": 46, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 3, "H": 70})
    ws.freeze_panes = "B5"
    return ws


def build_assumptions(bk: Book, res: dict, hrows: dict):
    i = res["inputs"]
    ws = bk.sheet("Assumptions")
    title(ws, "Assumptions - change the blue cells",
          "Blue cells are inputs. Everything else in the workbook is a formula. Rates as percentages; money in KES m.")
    header(ws, 4, ["Input", "Value", "FY2027", "FY2028", "FY2029", "FY2030", "FY2031", "Source / note"])
    widths(ws, {"A": 46, "B": 14, "C": 11, "D": 11, "E": 11, "F": 11, "G": 11, "H": 80})
    r = 5
    rows = {}
    mkt = data.market()

    def scalar(nm, label, value, fmt, note, is_input=True):
        nonlocal r
        put(ws, f"A{r}", label)
        if is_input:
            inp(ws, f"B{r}", value, fmt)
        else:
            fx(ws, f"B{r}", value, fmt)
        put(ws, f"H{r}", note, font=SUB)
        bk.name(nm, ws, f"B{r}")
        rows[nm] = r
        r += 1

    section(ws, r, "Market data"); r += 1
    scalar("SharePrice", "Share price, KES (close 29 Dec 2026)", i["share_price"], KES, "AFX / MyStocks / Kingdom Securities (m1-m3)")
    scalar("Shares", "Shares in issue (m)", f"=Historicals!F{hrows['shares']}", '#,##0.000', "40,065,428,000 ordinary shares (annual reports)", False)
    scalar("Wk52Low", "52-week low, KES", i["week52_low"], KES, "MyStocks (m2), 29 Dec 2026")
    scalar("Wk52High", "52-week high, KES", i["week52_high"], KES, "MyStocks (m2), 29 Dec 2026")
    r += 1
    section(ws, r, "Cost of capital"); r += 1
    scalar("RiskFree", "Kenya 10-year government bond yield", i["rf"], PCT2, "Trading Economics (m9), 29 Dec 2026")
    scalar("KenyaDS", "Kenya sovereign default spread (Damodaran)", i["kenya_default_spread"], PCT2, "Damodaran ctryprem, 5 Jan 2026 (m14)")
    scalar("MatureERP", "Mature-market equity risk premium", i["mature_erp"], PCT2, "Damodaran (m14): total ERP of Aaa countries")
    scalar("KenyaCRP", "Kenya country risk premium", i["kenya_crp"], PCT2, "Damodaran (m14)")
    scalar("EthCRP", "Ethiopia country risk premium", i["ethiopia_crp"], PCT2, "Damodaran (m14)")
    scalar("BetaSCOM", "Equity beta", i["beta"], '0.00', "Bloomberg adjusted, 1y weekly vs NSE 20, via Rock IB (m17)")
    scalar("USDSovYld", "Kenya 2036 USD Eurobond yield (for the USD build)", i["usd_sovereign_yield"], PCT2, "CBK weekly bulletin 24 Dec 2026 (m10)")
    scalar("CostDebt", "Pre-tax cost of debt", i["kd_pre_tax"], PCT2, "Green MTN coupon 10.40% (AR 2026 note 16); Kenya bank facilities avg 10.6%")
    scalar("TaxRate", "Corporate tax rate (Kenya)", i["tax_rate"], PCT, "PwC tax summaries (m15)")
    scalar("Borrowings", "Group borrowings, 30 Sep 2026 (KES m)", f"=Historicals!G{hrows[('balance_sheet', 'borrowings_current')]}+Historicals!G{hrows[('balance_sheet', 'borrowings_non_current')]}",
           KESM, "HY27 booklet p.15 / p.22", False)
    scalar("LeasesLicence", "Lease liabilities & licence payables, 30 Sep 2026", data.supplementary()["net_debt_30-Sep-2026"]["group_lease_liabilities_and_licence_payables"]["value"],
           KESM, "HY27 booklet p.22 (includes the Kenya spectrum licence payable)")
    scalar("KeMethod", "Cost-of-equity method (1-5, see WACC sheet; base = 2)", 2, '0', "1 KES yield + beta x mature ERP | 2 Damodaran (base) | 3 KES yield + beta x (ERP + CRP - spread) | 4 USD build | 5 full stack")
    scalar("EthBeta", "Ethiopia beta (all-equity, start-up)", i["eth_beta"], '0.00', "Judgement: no observable beta; above Kenya's 0.86")
    scalar("RockWACC", "Rock Investment Bank WACC (context only)", i["rock_wacc"], PCT2, "Rock IB initiation, Jul 2026 (m17)")
    r += 1
    section(ws, r, "Valuation"); r += 1
    scalar("TermGrowth", "Terminal growth (nominal KES)", i["terminal_growth"], PCT, "IMF WEO Oct 2026: Kenya CPI 5.0% (2031) + 1.0% real")
    scalar("FirstMid", "Discount time of the first (H2 FY27) cash flow, years", i["first_period_mid"], YRS, "Mid-point of Oct 2026 - Mar 2027 = 31 Dec 2026 = valuation date")
    scalar("EthScenario", "Ethiopia scenario (1 bear, 2 base, 3 bull)", 2, '0', "See Ethiopia sheet")
    scalar("Payout", "Dividend payout ratio (DDM)", i["payout"], PCT, "FY22-FY26 average 77%; FY26 84%")
    scalar("DDMFirst", "DDM: time of FY27 dividends, years", i["ddm_first_period"], YRS, "Interim ~Mar 2027, final ~Aug 2027")
    scalar("BuyAbove", "Rating: Buy if upside above", i["buy_above"], PCT, "Rating rule")
    scalar("SellBelow", "Rating: Sell if upside below", i["sell_below"], PCT, "Rating rule")
    r += 1
    section(ws, r, "Balance sheet items for the bridge (30 Sep 2026)"); r += 1
    sup = data.supplementary()["net_debt_30-Sep-2026"]
    scalar("GroupND", "Group net debt incl. leases & licence payables", sup["group_net_debt"]["value"], KESM, "HY27 booklet p.22")
    scalar("KenyaNDbn", "Kenya net debt, KES bn (as printed)", sup["kenya_net_debt_bn"]["value"], '0.0', "HY27 investor presentation slide 51")
    scalar("KenyaND", "Kenya net debt (KES m)", "=KenyaNDbn*1000", KESM, "", False)
    scalar("EthND", "Ethiopia & holding companies net debt", "=GroupND-KenyaND", KESM, "Group less Kenya", False)
    scalar("Assoc", "Investments in associates & JV (book)", f"=Historicals!G{hrows[('balance_sheet', 'investments_in_associates_jv')]}", KESM, "HY27 booklet p.15", False)
    scalar("NCIBook", "Non-controlling interests (book, for comps)", f"=Historicals!G{hrows[('balance_sheet', 'non_controlling_interests')]}", KESM, "HY27 booklet p.15", False)
    scalar("EthOwn", "Safaricom's effective interest in Safaricom Ethiopia", i["eth_ownership"], PCT2, "HY27 booklet p.27 (30 Sep 2026)")
    r += 1
    section(ws, r, "Kenya base year and H1 FY2027 actuals"); r += 1
    seg = lambda s, f, col: f"=Historicals!{col}{hrows[('seg', s, f)]}"
    scalar("KenyaRevFY", "Kenya total revenue FY2026", seg("kenya", "total_revenue", "F"), KESM, "FY26 booklet p.20", False)
    scalar("KenyaHRev", "Kenya revenue H1 FY27", seg("kenya", "total_revenue", "G"), KESM, "HY27 booklet p.19", False)
    scalar("KenyaHEBITDA", "Kenya EBITDA H1 FY27", seg("kenya", "ebitda", "G"), KESM, "HY27 booklet p.19", False)
    scalar("KenyaHEBIT", "Kenya EBIT H1 FY27", seg("kenya", "ebit", "G"), KESM, "HY27 booklet p.19", False)
    scalar("KenyaHCapex", "Kenya capex H1 FY27", seg("kenya", "capex", "G"), KESM, "HY27 presentation slide 52", False)
    scalar("KenyaHNF", "Kenya net finance cost H1 FY27", data.supplementary()["kenya_h1fy27"]["net_finance_cost"]["value"], KESM, "HY27 booklet p.24")
    scalar("GroupHNF", "Group net finance cost H1 FY27", f"=Historicals!G{hrows[('income_statement', 'net_finance_cost')]}", KESM, "HY27 booklet p.14", False)
    scalar("KenyaNF", "Kenya net finance cost a year (H1 x 2)", "=2*KenyaHNF", KESM, "Run-rate", False)
    scalar("EthNF", "Ethiopia & other net finance cost a year", "=2*(GroupHNF-KenyaHNF)", KESM, "Run-rate", False)
    r += 1
    section(ws, r, "Kenya forecast drivers (per year)"); r += 1
    k = i["kenya"]

    def yearly(key, label, values, fmt, note, first_formula=None):
        nonlocal r
        put(ws, f"A{r}", label)
        for col, v in zip(YCOLS, values):
            if v is None:
                continue
            inp(ws, f"{col}{r}", v, fmt)
        put(ws, f"H{r}", note, font=SUB)
        rows[key] = r
        r += 1

    yearly("k_growth", "Kenya revenue growth", k["rev_growth"], PCT, "FY27 anchored to H1 run-rate (+12.5%) and FY26 (+8.1%); fades to terminal")
    yearly("k_margin", "Kenya EBIT margin", k["ebit_margin"], PCT, "FY27 lands at top of Kenya EBIT guidance (195-199bn); FY26 44.2%")
    yearly("k_capexpct", "Kenya capex % revenue (FY28 on)", k["capex_pct"], PCT, "FY22-FY26 average 13.5%")
    scalar("KenyaCapexFY", "Kenya capex FY2027 (KES m)", k["capex_fy27"], KESM, "Mid-point of guidance 58-61bn")
    scalar("DApct", "Kenya D&A % revenue", k["da_pct"], PCT, "FY26 12.5%")
    scalar("LeasePct", "New leases (RoU additions) % revenue", k["lease_pct"], PCT, "FY26 RoU depreciation / revenue 2.0%; Kenya H1 FY27 lease outflow 2.0%")
    scalar("NWCPct", "Working-capital investment % of incremental revenue", k["nwc_pct"], PCT, "Negative working capital: assume no release (conservative)")
    r += 1
    section(ws, r, "Ethiopia scenarios (per year)"); r += 1
    scalar("EthRevFY", "Ethiopia total revenue FY2026", seg("ethiopia", "total_revenue", "F"), KESM, "FY26 booklet p.20", False)
    scalar("EthHEBITDA", "Ethiopia EBITDA H1 FY27", seg("ethiopia", "ebitda", "G"), KESM, "HY27 booklet p.19", False)
    scalar("EthHCapex", "Ethiopia capex H1 FY27", seg("ethiopia", "capex", "G"), KESM, "HY27 presentation slide 52", False)
    scalar("EthDA", "Ethiopia D&A excl. IAS 29 (KES m a year, P&L only)", i["eth_da"], KESM, "FY26 22.4bn less 7.4bn IAS 29 unwinding")
    for name in ("bear", "base", "bull"):
        sc = i["eth_scenarios"][name]
        yearly(f"e_{name}_growth", f"{name.title()}: revenue growth", sc["rev_growth"], PCT, "")
        yearly(f"e_{name}_margin", f"{name.title()}: EBITDA margin", sc["ebitda_margin"], PCT, "")
        put(ws, f"A{r}", f"{name.title()}: capex FY27 (KES m) / % revenue FY28 on")
        inp(ws, f"C{r}", sc["capex_fy27"], KESM)
        for col, v in zip(YCOLS[1:], sc["capex_pct"][1:]):
            inp(ws, f"{col}{r}", v, PCT)
        rows[f"e_{name}_capex"] = r
        put(ws, f"H{r}", {"bear": "Top of FY27 capex guidance (6-9bn)", "base": "Mid-point of FY27 guidance", "bull": "Bottom of FY27 guidance"}[name], font=SUB)
        r += 1
    r += 1
    section(ws, r, "Assumption register: what we assumed and why"); r += 1
    header(ws, r, ["Assumption", "Value", "", "", "", "", "", "Basis / reasoning"])
    r += 1
    for row in assumption_rows(i):
        put(ws, f"A{r}", f"{row['group']}: {row['label']}")
        put(ws, f"B{r}", row["value"])
        ws.merge_cells(f"B{r}:G{r}")
        put(ws, f"H{r}", row["basis"])
        ws[f"H{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"A{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws[f"B{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 15 * max(2, len(row["basis"]) // 95 + 1)
        r += 1
    ws.freeze_panes = "B5"
    return ws, rows


def build_comps(bk: Book, res: dict):
    ws = bk.sheet("Comps")
    title(ws, "Trading comparables",
          "Peer multiples from StockAnalysis (29 Dec 2026), as computed by that site. Medians exclude Vodacom (related party; trailing P/E distorted).")
    header(ws, 4, ["Peer", "Ticker", "EV/EBITDA (trailing)", "P/E trailing", "P/E forward", "Dividend yield", "Beta 5y", "Note"])
    peers = data.peers()
    rows = {}
    r = 5
    for p in peers:
        put(ws, f"A{r}", p["name"])
        put(ws, f"B{r}", p["ticker"])
        inp(ws, f"C{r}", p["ev_ebitda"], MULT)
        inp(ws, f"D{r}", p["pe_trailing"], '0.00')
        inp(ws, f"E{r}", p["pe_forward"], '0.00')
        inp(ws, f"F{r}", p["dividend_yield_pct"] / 100, PCT2)
        inp(ws, f"G{r}", p["beta_5y"], '0.00')
        put(ws, f"H{r}", "Related party (Safaricom's parent shareholder); trailing P/E looks inflated by a one-off gain - excluded from medians"
            if p["name"].startswith("Vodacom") else "", font=SUB)
        rows[p["name"]] = r
        r += 1
    ex = [rows[p["name"]] for p in peers if not p["name"].startswith("Vodacom")]
    allr = [rows[p["name"]] for p in peers]
    r += 1
    put(ws, f"A{r}", "Median excl. Vodacom", bold=True)
    for col in "CDE":
        fx(ws, f"{col}{r}", f"=MEDIAN({','.join(col + str(x) for x in ex)})", MULT if col == "C" else '0.00', bold=True)
    med = r
    r += 1
    put(ws, f"A{r}", "Lowest excl. Vodacom")
    for col in "CDE":
        fx(ws, f"{col}{r}", f"=MIN({','.join(col + str(x) for x in ex)})", MULT if col == "C" else '0.00')
    lo = r
    r += 1
    put(ws, f"A{r}", "Highest excl. Vodacom")
    for col in "CDE":
        fx(ws, f"{col}{r}", f"=MAX({','.join(col + str(x) for x in ex)})", MULT if col == "C" else '0.00')
    hi = r
    r += 1
    put(ws, f"A{r}", "Highest incl. Vodacom (Ethiopia bull exit multiple)")
    fx(ws, f"C{r}", f"=MAX(C{allr[0]}:C{allr[-1]})", MULT)
    hi_all = r
    bk.name("EVEBITDAMedian", ws, f"C{med}")
    bk.name("EVEBITDAMin", ws, f"C{lo}")
    bk.name("EVEBITDAMaxAll", ws, f"C{hi_all}")
    r += 2

    section(ws, r, "Safaricom metrics and equity bridge for multiples"); r += 1
    put(ws, f"A{r}", "Group EBITDA FY2026A"); fx(ws, f"B{r}", f"=Historicals!F{bk._hrows[('income_statement', 'ebitda')]}", KESM); e26 = r; r += 1
    put(ws, f"A{r}", "Group EBITDA FY2027E"); fx(ws, f"B{r}", f"=Forecast!C{bk._frows['g_ebitda']}", KESM); e27 = r; r += 1
    put(ws, f"A{r}", "Basic EPS FY2026A (KES)"); fx(ws, f"B{r}", f"=Historicals!F{bk._hrows[('income_statement', 'basic_eps_kes')]}", KES); p26 = r; r += 1
    put(ws, f"A{r}", "EPS FY2027E (KES, excl. IAS 29)"); fx(ws, f"B{r}", f"=Forecast!C{bk._frows['g_eps']}", KES); p27 = r; r += 1
    put(ws, f"A{r}", "EV to equity: - net debt - NCI (book) + associates"); fx(ws, f"B{r}", "=-GroupND-NCIBook+Assoc", KESM); adj = r
    bk.check("comps.bridge_adjustment", ws, f"B{adj}", res["comps"]["bridge_adjustment"]); r += 2

    header(ws, r, ["Method", "Peer multiple", "Safaricom metric", "Implied price (median)", "Low", "High", "", "Note"]); r += 1
    cp = res["comps"]["methods"]
    meth_rows = {}
    spec = [
        ("ev_ebitda_fy26a", f"C{med}", f"C{lo}", f"C{hi}", f"B{e26}", True, "Trailing peer multiples on trailing EBITDA (like for like)"),
        ("ev_ebitda_fy27e", f"C{med}", f"C{lo}", f"C{hi}", f"B{e27}", True, "Trailing multiples on forward EBITDA: flattering to Safaricom; no forward peer EV/EBITDA available"),
        ("pe_fy27e", f"E{med}", f"E{lo}", f"E{hi}", f"B{p27}", False, "Forward peer P/E on our FY27E EPS"),
        ("pe_fy26a", f"D{med}", f"D{lo}", f"D{hi}", f"B{p26}", False, "Shown only: MTN and Airtel trailing earnings are depressed by FX losses, inflating their P/E"),
    ]
    for key, m, l, h, metric, is_ev, note in spec:
        put(ws, f"A{r}", cp[key]["label"])
        fx(ws, f"B{r}", f"={m}", MULT if is_ev else '0.00')
        fx(ws, f"C{r}", f"={metric}", KESM if is_ev else KES)
        for col, mm in (("D", m), ("E", l), ("F", h)):
            if is_ev:
                fx(ws, f"{col}{r}", f"=({mm}*C{r}+$B${adj})/Shares", KES, bold=(col == "D"))
            else:
                fx(ws, f"{col}{r}", f"={mm}*C{r}", KES, bold=(col == "D"))
        bk.check(f"comps.{key}.price", ws, f"D{r}", cp[key]["price"])
        bk.check(f"comps.{key}.low", ws, f"E{r}", cp[key]["low"])
        bk.check(f"comps.{key}.high", ws, f"F{r}", cp[key]["high"])
        put(ws, f"H{r}", note, font=SUB)
        meth_rows[key] = r
        r += 1
    put(ws, f"A{r}", "Comps range (EV/EBITDA x2, forward P/E)", bold=True)
    core = [f"D{meth_rows[k]}" for k in ("ev_ebitda_fy26a", "ev_ebitda_fy27e", "pe_fy27e")]
    fx(ws, f"D{r}", f"=AVERAGE({','.join(core)})", KES, bold=True)
    fx(ws, f"E{r}", f"=MIN({','.join(core)})", KES, bold=True)
    fx(ws, f"F{r}", f"=MAX({','.join(core)})", KES, bold=True)
    bk.name("CompsMid", ws, f"D{r}"); bk.name("CompsLow", ws, f"E{r}"); bk.name("CompsHigh", ws, f"F{r}")
    bk.check("comps.range_low", ws, f"E{r}", res["comps"]["range"][0])
    bk.check("comps.range_high", ws, f"F{r}", res["comps"]["range"][1])
    r += 1
    put(ws, f"A{r}", "For reference: Vodacom forward P/E x FY27E EPS")
    fx(ws, f"D{r}", f"=E{rows[next(p['name'] for p in peers if p['name'].startswith('Vodacom'))]}*B{p27}", KES)
    r += 2

    section(ws, r, "Safaricom at the market price"); r += 1
    put(ws, f"A{r}", "Enterprise value (market cap + net debt + NCI - associates)")
    fx(ws, f"B{r}", "=SharePrice*Shares+GroupND+NCIBook-Assoc", KESM); ev = r; r += 1
    for lab, f, fmt in [("EV/EBITDA FY2026A", f"=B{ev}/B{e26}", MULT), ("EV/EBITDA FY2027E", f"=B{ev}/B{e27}", MULT),
                        ("P/E FY2026A", f"=SharePrice/B{p26}", '0.00'), ("P/E FY2027E", f"=SharePrice/B{p27}", '0.00'),
                        ("Dividend yield FY2026 (DPS 2.00)", f"=Historicals!F{bk._hrows[('income_statement', 'dps_total_kes')]}/SharePrice", PCT2),
                        ("Dividend yield FY2027E", f"=Forecast!C{bk._frows['g_dps']}/SharePrice", PCT2)]:
        put(ws, f"A{r}", lab); fx(ws, f"B{r}", f, fmt); r += 1
    r += 1
    section(ws, r, "Published analyst targets (context only - not an input to our target)"); r += 1
    tg = data.market()["analyst_targets"]
    put(ws, f"A{r}", "Rock Investment Bank, Jul 2026 (12-month target)"); inp(ws, f"B{r}", tg[0]["target_price_kes"], KES); bk.name("RockTP", ws, f"B{r}"); r += 1
    put(ws, f"A{r}", "Consensus mean (6 analysts, S&P Global via StockAnalysis)"); inp(ws, f"B{r}", tg[1]["target_price_kes"], KES); bk.name("ConsMean", ws, f"B{r}"); r += 1
    put(ws, f"A{r}", "Consensus low"); inp(ws, f"B{r}", tg[1]["low_kes"], KES); r += 1
    put(ws, f"A{r}", "Consensus high"); inp(ws, f"B{r}", tg[1]["high_kes"], KES); bk.name("ConsHigh", ws, f"B{r}"); r += 1
    widths(ws, {"A": 52, "B": 16, "C": 16, "D": 18, "E": 12, "F": 12, "G": 9, "H": 80})
    return ws


def build_wacc(bk: Book, res: dict):
    ws = bk.sheet("WACC")
    title(ws, "Cost of capital (WACC)",
          "A KES government yield already contains Kenya's default risk. Adding the full country risk premium on top counts it twice.")
    widths(ws, {"A": 74, "B": 14, "C": 14, "D": 16, "E": 3, "F": 90})
    r = 4
    section(ws, r, "Cost of equity under five treatments of country risk", 6); r += 1
    header(ws, r, ["Treatment", "Cost of equity", "WACC", "Target price (KES)", "", "Formula"]); r += 1
    forms = {
        "kes_mature": ("=RiskFree+BetaSCOM*MatureERP", "Rf + beta x mature ERP"),
        "damodaran": ("=(RiskFree-KenyaDS)+BetaSCOM*(MatureERP+KenyaCRP)", "(Rf - default spread) + beta x (mature ERP + CRP)  [BASE]"),
        "kes_plus_excess_crp": ("=RiskFree+BetaSCOM*(MatureERP+KenyaCRP-KenyaDS)", "Rf + beta x (mature ERP + CRP - default spread)"),
        "usd_build": ("=(1+(USDSovYld-KenyaDS)+BetaSCOM*(MatureERP+KenyaCRP))*(1+RiskFree)/(1+USDSovYld)-1",
                      "USD Ke = (USD Eurobond - spread) + beta x total ERP; x (1 + KES yield) / (1 + USD yield)"),
        "full_stack": ("=RiskFree+BetaSCOM*(MatureERP+KenyaCRP)", "Rf + beta x (mature ERP + full CRP): double counts - shown, not used"),
    }
    ke_cells = []
    alt = {a["method"]: a for a in res["wacc_alternatives"]}
    for m in KE_METHODS:
        f, d = forms[m]
        put(ws, f"A{r}", KE_METHODS[m].split(":")[0] if m != "damodaran" else "Damodaran local-currency build (BASE)")
        fx(ws, f"B{r}", f, PCT2, bold=(m == "damodaran"))
        fx(ws, f"C{r}", f"=WeightE*B{r}+WeightD*KdAfterTax", PCT2)
        put(ws, f"F{r}", d, font=SUB)
        ke_cells.append(f"B{r}")
        bk.check(f"wacc_alt.{m}.ke", ws, f"B{r}", alt[m]["ke"])
        bk.check(f"wacc_alt.{m}.wacc", ws, f"C{r}", alt[m]["wacc"])
        bk._alt_rows[m] = r
        r += 1
    put(ws, f"A{r}", "Rock Investment Bank's published WACC (context)")
    fx(ws, f"B{r}", "=" + str(res["inputs"]["rock_ke"]), PCT2)
    ws[f"B{r}"].font = BLUE
    fx(ws, f"C{r}", "=RockWACC", PCT2)
    put(ws, f"F{r}", "Rf 13.63% (5y average), Kenya ERP 14.26%, beta 0.86; Ke averaged with another method to 21.22%; 85/15 weights", font=SUB)
    bk._alt_rows["rock_ib"] = r
    r += 2
    section(ws, r, "Selected WACC", 6); r += 1

    def line(nm, label, f, fmt, key=None, note=""):
        nonlocal r
        put(ws, f"A{r}", label)
        fx(ws, f"B{r}", f, fmt, bold=nm in ("WACC", "KeSel"))
        if nm:
            bk.name(nm, ws, f"B{r}")
        if key:
            bk.check(key, ws, f"B{r}", key_val(key))
        put(ws, f"F{r}", note, font=SUB)
        r += 1

    w = res["wacc"]

    def key_val(k):
        return {"wacc.ke": w["ke"], "wacc.we": w["we"], "wacc.wd": w["wd"], "wacc.kd_after_tax": w["kd_after_tax"],
                "wacc.wacc": w["wacc"], "wacc.equity_value_mkt": w["equity_value_mkt"], "wacc.debt": w["debt"],
                "ethiopia_rate": res["ethiopia_rate"]}[k]

    line("KeSel", "Cost of equity (selected method)", f"=CHOOSE(KeMethod,{','.join(ke_cells)})", PCT2, "wacc.ke", "Assumptions!KeMethod picks the row above")
    line("MktCap", "Market value of equity (KES m)", "=SharePrice*Shares", KESM, "wacc.equity_value_mkt", "33.55 x 40,065.428m shares")
    line("GrossDebt", "Gross debt incl. leases & licence payables (KES m)", "=Borrowings+LeasesLicence", KESM, "wacc.debt", "Book value as a proxy for market value")
    line("WeightE", "Weight of equity", "=MktCap/(MktCap+GrossDebt)", PCT2, "wacc.we")
    line("WeightD", "Weight of debt", "=GrossDebt/(MktCap+GrossDebt)", PCT2, "wacc.wd")
    line("KdAfterTax", "After-tax cost of debt", "=CostDebt*(1-TaxRate)", PCT2, "wacc.kd_after_tax")
    line("WACC", "WACC", "=WeightE*KeSel+WeightD*KdAfterTax", PCT2, "wacc.wacc")
    line("WACCvsG", "Check: WACC above terminal growth?", '=IF(WACC>TermGrowth,"OK","ERROR - WACC must exceed g")', None)
    r += 1
    section(ws, r, "Ethiopia discount rate (KES terms, all equity)", 6); r += 1
    line("EthRate", "Ethiopia cost of capital", "=(RiskFree-KenyaDS)+EthBeta*(MatureERP+EthCRP)", PCT2, "ethiopia_rate",
         "Same build as the base case with Ethiopia's CRP and a beta of 1.0")
    return ws


def build_forecast(bk: Book, res: dict, arows: dict):
    ws = bk.sheet("Forecast")
    title(ws, "Forecast FY2027E-FY2031E (KES m, years to 31 March)",
          "Kenya drives the DCF. Ethiopia follows the scenario selected on Assumptions. Group P&L excludes IAS 29 (as guidance does).")
    widths(ws, {"A": 46, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 60})
    header(ws, 4, ["Kenya", "H1 FY27A", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Note"])
    A = "Assumptions!"
    rows = {}
    r = 5
    kd = res["kenya_dcf"]["rows"]

    def setrow(key, label, h1, fn, fmt=KESM, note="", bold=False, check=None):
        nonlocal r
        put(ws, f"A{r}", label, bold=bold)
        if h1 is not None:
            fx(ws, f"B{r}", h1, fmt, bold=bold)
        for j, c in enumerate(YCOLS):
            fx(ws, f"{c}{r}", fn(j, c), fmt, bold=bold)
            if check:
                bk.check(f"kenya.{kd[j]['year']}.{check}", ws, f"{c}{r}", kd[j][check])
        put(ws, f"H{r}", note, font=SUB)
        rows[key] = r
        r += 1

    setrow("rev", "Revenue", "=KenyaHRev", lambda j, c: f"={'KenyaRevFY' if j == 0 else YCOLS[j - 1] + str(r)}*(1+{A}{c}{arows['k_growth']})", check="revenue")
    setrow("growth", "  growth", None, lambda j, c: f"={A}{c}{arows['k_growth']}", PCT)
    setrow("margin", "  EBIT margin", f"=B{rows['rev'] + 3}/B{rows['rev']}", lambda j, c: f"={A}{c}{arows['k_margin']}", PCT)
    setrow("ebit", "EBIT", "=KenyaHEBIT", lambda j, c: f"={c}{rows['rev']}*{c}{rows['margin']}", check="ebit")
    setrow("da", "D&A", "=KenyaHEBITDA-KenyaHEBIT", lambda j, c: f"={c}{rows['rev']}*DApct", check="da")
    setrow("ebitda", "EBITDA", f"=B{rows['ebit']}+B{rows['ebit'] + 1}", lambda j, c: f"={c}{rows['ebit']}+{c}{rows['da']}", bold=True, check="ebitda")
    setrow("tax", "Tax on EBIT", f"=B{rows['ebit']}*TaxRate", lambda j, c: f"={c}{rows['ebit']}*TaxRate")
    setrow("nopat", "NOPAT", f"=B{rows['ebit']}-B{rows['tax']}", lambda j, c: f"={c}{rows['ebit']}-{c}{rows['tax']}")
    setrow("capex", "Capex", "=KenyaHCapex", lambda j, c: "=KenyaCapexFY" if j == 0 else f"={c}{rows['rev']}*{A}{c}{arows['k_capexpct']}", check="capex")
    setrow("lease", "New leases (RoU additions)", f"=B{rows['rev']}*LeasePct", lambda j, c: f"={c}{rows['rev']}*LeasePct", check="lease")
    setrow("dnwc", "Investment in working capital", "=0",
           lambda j, c: f"=NWCPct*({c}{rows['rev']}-{'KenyaRevFY' if j == 0 else YCOLS[j - 1] + str(rows['rev'])})")
    setrow("fcff", "Free cash flow to the firm (FCFF)", f"=B{rows['nopat']}+B{rows['da']}-B{rows['capex']}-B{rows['lease']}-B{rows['dnwc']}",
           lambda j, c: f"={c}{rows['nopat']}+{c}{rows['da']}-{c}{rows['capex']}-{c}{rows['lease']}-{c}{rows['dnwc']}", bold=True, check="fcff",
           note="NOPAT + D&A - capex - new leases - working capital")
    bk.check("kenya.h1_fcff", ws, f"B{rows['fcff']}", res["kenya_dcf"]["h1_fcff"])
    # fix the H1 margin formula now that the EBIT row is known
    ws[f"B{rows['margin']}"].value = f"=B{rows['ebit']}/B{rows['rev']}"
    r += 1

    header(ws, r, ["Group P&L (excl. IAS 29)", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Note"]); r += 1
    pnl = res["group_pnl"]

    def grow(key, label, fn, fmt=KESM, note="", bold=False, check=None):
        nonlocal r
        put(ws, f"A{r}", label, bold=bold)
        for j, c in enumerate(YCOLS):
            fx(ws, f"{c}{r}", fn(j, c), fmt, bold=bold)
            if check:
                bk.check(f"pnl.{pnl[j]['year']}.{check}", ws, f"{c}{r}", pnl[j][check])
        put(ws, f"H{r}", note, font=SUB)
        rows[key] = r
        r += 1

    grow("e_rev", "Ethiopia revenue (active scenario)", lambda j, c: f"=Ethiopia!{c}{bk._erows['act_rev']}")
    grow("e_ebitda", "Ethiopia EBITDA (active scenario)", lambda j, c: f"=Ethiopia!{c}{bk._erows['act_ebitda']}")
    grow("e_ebit", "Ethiopia EBIT", lambda j, c: f"={c}{rows['e_ebitda']}-EthDA", check="ethiopia_ebit", note="EBITDA less D&A excl. IAS 29")
    grow("g_rev", "Group revenue", lambda j, c: f"={c}{rows['rev']}+{c}{rows['e_rev']}", check="revenue", note="Kenya + Ethiopia (eliminations ignored; FY26 they were 0.4% of revenue)")
    grow("g_ebitda", "Group EBITDA", lambda j, c: f"={c}{rows['ebitda']}+{c}{rows['e_ebitda']}", check="ebitda", bold=True)
    grow("g_ebit", "Group EBIT", lambda j, c: f"={c}{rows['ebit']}+{c}{rows['e_ebit']}", check="ebit")
    grow("k_pat", "Kenya profit after tax", lambda j, c: f"=({c}{rows['ebit']}+KenyaNF)*(1-TaxRate)", check="kenya_pat")
    grow("e_pat", "Ethiopia profit after tax (100%)", lambda j, c: f"={c}{rows['e_ebit']}+EthNF", check="ethiopia_pat", note="No tax while loss-making")
    grow("g_pat", "Group profit after tax", lambda j, c: f"={c}{rows['k_pat']}+{c}{rows['e_pat']}", check="pat")
    grow("g_nci", "Non-controlling interest share", lambda j, c: f"=(1-EthOwn)*{c}{rows['e_pat']}", check="nci")
    grow("g_owners", "Profit attributable to owners", lambda j, c: f"={c}{rows['k_pat']}+EthOwn*{c}{rows['e_pat']}", check="owners_profit", bold=True)
    grow("g_eps", "EPS (KES)", lambda j, c: f"={c}{rows['g_owners']}/Shares", KES, check="eps", bold=True)
    grow("g_dps", "DPS (KES)", lambda j, c: f"={c}{rows['g_eps']}*Payout", KES, check="dps")
    r += 1
    header(ws, r, ["FY2027 guidance check (KES bn)", "Low", "High", "Model", "Inside?", "", "", ""]); r += 1
    g = res["inputs"]["guidance"]
    for lab, rng, f in [("Kenya EBIT", g["kenya_ebit_bn"], f"=C{rows['ebit']}/1000"),
                        ("Ethiopia EBIT (excl. IAS 29)", g["ethiopia_ebit_bn"], f"=C{rows['e_ebit']}/1000"),
                        ("Group EBIT (excl. IAS 29)", g["group_ebit_bn"], f"=C{rows['g_ebit']}/1000"),
                        ("Group capex", g["group_capex_bn"], f"=(C{rows['capex']}+Ethiopia!C{bk._erows['act_capex']})/1000")]:
        put(ws, f"A{r}", lab)
        inp(ws, f"B{r}", rng[0], '0.0'); inp(ws, f"C{r}", rng[1], '0.0')
        fx(ws, f"D{r}", f, '0.0')
        fx(ws, f"E{r}", f'=IF(AND(D{r}>=B{r},D{r}<=C{r}),"yes","no")')
        r += 1
    put(ws, f"A{r}", "Consensus FY27 revenue / EPS (S&P Global via StockAnalysis)")
    inp(ws, f"B{r}", data.market()["analyst_targets"][1]["fy2027_consensus"]["revenue_kes_bn"], '0.0')
    inp(ws, f"C{r}", data.market()["analyst_targets"][1]["fy2027_consensus"]["eps_kes"], '0.00')
    fx(ws, f"D{r}", f"=C{rows['g_rev']}/1000", '0.0'); fx(ws, f"E{r}", f"=C{rows['g_eps']}", '0.00')
    ws.freeze_panes = "B5"
    bk._frows = rows
    return ws


def build_ethiopia(bk: Book, res: dict, arows: dict):
    ws = bk.sheet("Ethiopia")
    title(ws, "Safaricom Ethiopia - scenario valuation (KES m)",
          "Loss-making, so valued separately: EBITDA - capex (no tax), exit EV/EBITDA at FY31, discounted at the Ethiopia rate. Equity floored at zero.")
    widths(ws, {"A": 44, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 50})
    A = "Assumptions!"
    erows = {}
    r = 4
    blocks = {}
    for name in ("bear", "base", "bull"):
        e = res["ethiopia"][name]
        header(ws, r, [f"{name.upper()} scenario", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", ""]); r += 1
        b = {}

        def row(key, label, fn, fmt=KESM, bold=False, chk=None):
            nonlocal r
            put(ws, f"A{r}", label, bold=bold)
            for j, c in enumerate(YCOLS):
                fx(ws, f"{c}{r}", fn(j, c), fmt, bold=bold)
                if chk:
                    bk.check(f"eth.{name}.{e['rows'][j]['year']}.{chk}", ws, f"{c}{r}", e["rows"][j][chk])
            b[key] = r
            r += 1

        row("rev", "Revenue", lambda j, c: f"={'EthRevFY' if j == 0 else YCOLS[j - 1] + str(r)}*(1+{A}{c}{arows[f'e_{name}_growth']})", chk="revenue")
        row("margin", "  EBITDA margin", lambda j, c: f"={A}{c}{arows[f'e_{name}_margin']}", PCT)
        row("ebitda", "EBITDA", lambda j, c: f"={c}{b['rev']}*{c}{b['margin']}", chk="ebitda")
        row("capex", "Capex", lambda j, c: f"={A}C{arows[f'e_{name}_capex']}" if j == 0 else f"={c}{b['rev']}*{A}{c}{arows[f'e_{name}_capex']}", chk="capex")
        row("fcf", "Free cash flow (EBITDA - capex)", lambda j, c: f"={c}{b['ebitda']}-{c}{b['capex']}", bold=True, chk="fcf")
        row("flow", "Cash flow counted (FY27: less H1 actual)", lambda j, c: f"={c}{b['fcf']}-(EthHEBITDA-EthHCapex)" if j == 0 else f"={c}{b['fcf']}")
        row("df", "Discount factor at Ethiopia rate", lambda j, c: f"=(1+EthRate)^(-DCF!{c}{bk._drows['per']})", '0.0000')
        row("pv", "Present value", lambda j, c: f"={c}{b['flow']}*{c}{b['df']}")

        def single(key, label, f, fmt=KESM, bold=False, chk=None, nm=None):
            nonlocal r
            put(ws, f"A{r}", label, bold=bold)
            fx(ws, f"C{r}", f, fmt, bold=bold)
            if chk is not None:
                bk.check(f"eth.{name}.{key}", ws, f"C{r}", chk)
            if nm:
                bk.name(nm, ws, f"C{r}")
            b[key] = r
            r += 1

        mult = {"bear": "EVEBITDAMin", "base": "EVEBITDAMedian", "bull": "EVEBITDAMaxAll"}[name]
        single("sum_pv", "Sum of PV of cash flows", f"=SUM(C{b['pv']}:G{b['pv']})", chk=e["pv_flows"])
        single("mult", "Exit EV/EBITDA (from Comps)", f"={mult}", MULT, chk=e["exit_multiple"])
        single("tv", "Terminal value at FY31 (EBITDA x multiple)", f"=G{b['ebitda']}*C{b['mult']}", chk=e["terminal_value"])
        single("pv_tv", "PV of terminal value", f"=C{b['tv']}*(1+EthRate)^(-TVPeriod)", chk=e["pv_terminal_value"])
        single("ev", "Enterprise value (100%)", f"=C{b['sum_pv']}+C{b['pv_tv']}", bold=True, chk=e["ev"])
        single("nd", "less net debt (Ethiopia & holdcos)", "=EthND", chk=e["net_debt"])
        single("eq", "Equity value 100% (floored at zero)", f"=MAX(0,C{b['ev']}-C{b['nd']})", bold=True, chk=e["equity_100"])
        single("nci", "less non-controlling interest", f"=C{b['eq']}*(1-EthOwn)", chk=e["nci"])
        single("scom", "Safaricom's share", f"=C{b['eq']}*EthOwn", bold=True, chk=e["scom_share"],
               nm={"bear": "EthScomBear", "base": "EthScomBase", "bull": "EthScomBull"}[name])
        blocks[name] = b
        r += 1

    header(ws, r, ["ACTIVE scenario (Assumptions!EthScenario)", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", ""]); r += 1
    for key, label in (("rev", "Revenue"), ("ebitda", "EBITDA"), ("capex", "Capex")):
        put(ws, f"A{r}", label)
        for c in YCOLS:
            fx(ws, f"{c}{r}", f"=CHOOSE(EthScenario,{c}{blocks['bear'][key]},{c}{blocks['base'][key]},{c}{blocks['bull'][key]})", KESM)
        erows[f"act_{key}"] = r
        r += 1
    for key, label, nm in (("ev", "Enterprise value (100%)", "EthEV"), ("eq", "Equity value (100%)", "EthEq100"),
                           ("nci", "Non-controlling interest", "EthNCI"), ("scom", "Safaricom's share", "EthScom")):
        put(ws, f"A{r}", label, bold=(key == "scom"))
        fx(ws, f"C{r}", f"=CHOOSE(EthScenario,C{blocks['bear'][key]},C{blocks['base'][key]},C{blocks['bull'][key]})", KESM, bold=(key == "scom"))
        bk.name(nm, ws, f"C{r}")
        r += 1
    bk._erows = erows
    return ws


def price_formula(w: str, g: str, margin: str | None = None) -> str:
    """Closed-form target price at WACC `w` and growth `g` (Excel expressions), optionally with a flat FY28-31 EBIT margin."""
    d = bk_rows["d"]
    f = bk_rows["f"]
    per_all = f"DCF!$C${d['per']}:$G${d['per']}"
    flows_all = f"DCF!$C${d['flow']}:$G${d['flow']}"
    if margin is None:
        pv = f"SUMPRODUCT({flows_all},(1+{w})^(-{per_all}))"
        last = f"Forecast!$G${f['fcff']}"
    else:
        adj = f"Forecast!$D${f['rev']}:$G${f['rev']}*({margin}-Forecast!$D${f['margin']}:$G${f['margin']})*(1-TaxRate)"
        pv = (f"DCF!$C${d['flow']}*(1+{w})^(-DCF!$C${d['per']})"
              f"+SUMPRODUCT(DCF!$D${d['flow']}:$G${d['flow']}+{adj},(1+{w})^(-DCF!$D${d['per']}:$G${d['per']}))")
        last = f"(Forecast!$G${f['fcff']}+Forecast!$G${f['rev']}*({margin}-Forecast!$G${f['margin']})*(1-TaxRate))"
    tv = f"{last}*(1+{g})/({w}-{g})*(1+{w})^(-TVPeriod)"
    return f"=({pv}+{tv}-KenyaND+Assoc+EthScom)/Shares"


bk_rows: dict = {}


def build_dcf(bk: Book, res: dict):
    ws = bk.sheet("DCF")
    title(ws, "Kenya DCF and sum-of-the-parts bridge (KES m)",
          "Valuation date 31 Dec 2026. Net debt at 30 Sep 2026, so only cash flows from 1 Oct 2026 count (H2 FY27 = FY27E less H1 FY27A).")
    widths(ws, {"A": 52, "B": 6, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 60})
    kd = res["kenya_dcf"]
    F = "Forecast!"
    fr = bk._frows
    d = {}
    r = 4
    header(ws, r, ["Kenya FCFF", "", "H2 FY2027", "FY2028E", "FY2029E", "FY2030E", "FY2031E", "Note"]); r += 1
    put(ws, f"A{r}", "Discount time (years from 31 Dec 2026, mid-period)")
    for j, c in enumerate(YCOLS):
        fx(ws, f"{c}{r}", "=FirstMid" if j == 0 else (f"=C{r}+0.75" if j == 1 else f"={YCOLS[j - 1]}{r}+1"), YRS)
        bk.check(f"dcf.period.{j}", ws, f"{c}{r}", kd["periods"][j])
    d["per"] = r; r += 1
    put(ws, f"A{r}", "FCFF counted")
    for j, c in enumerate(YCOLS):
        fx(ws, f"{c}{r}", f"={F}C{fr['fcff']}-{F}B{fr['fcff']}" if j == 0 else f"={F}{c}{fr['fcff']}", KESM)
        bk.check(f"dcf.flow.{j}", ws, f"{c}{r}", kd["flows"][j])
    put(ws, f"H{r}", "H2 FY27 = full-year FY27E less H1 FY27 actual", font=SUB)
    d["flow"] = r; r += 1
    put(ws, f"A{r}", "Discount factor at WACC")
    for c in YCOLS:
        fx(ws, f"{c}{r}", f"=(1+WACC)^(-{c}{d['per']})", '0.0000')
    d["df"] = r; r += 1
    put(ws, f"A{r}", "Present value")
    for j, c in enumerate(YCOLS):
        fx(ws, f"{c}{r}", f"={c}{d['flow']}*{c}{d['df']}", KESM)
        bk.check(f"dcf.pv.{j}", ws, f"{c}{r}", kd["pv_flows"][j])
    d["pv"] = r; r += 2
    bk_rows["d"] = d
    bk_rows["f"] = fr
    bk._drows = d

    def line(key, label, f, fmt=KESM, bold=False, chk=None, nm=None, note="", fill=None):
        nonlocal r
        put(ws, f"A{r}", label, bold=bold)
        fx(ws, f"C{r}", f, fmt, bold=bold, fill=fill)
        if chk is not None:
            bk.check(key, ws, f"C{r}", chk)
        if nm:
            bk.name(nm, ws, f"C{r}")
        put(ws, f"H{r}", note, font=SUB)
        d[key] = r
        r += 1

    br = res["bridge"]
    section(ws, r, "Enterprise value - Kenya"); r += 1
    line("dcf.sum_pv", "Sum of PV of FCFF", f"=SUM(C{d['pv']}:G{d['pv']})", chk=kd["sum_pv_flows"])
    line("dcf.tv_period", "Terminal value time (end FY2031)", f"=G{d['per']}+0.5", YRS, chk=kd["tv_period"], nm="TVPeriod")
    line("dcf.tv", "Terminal value at 31 Mar 2031 = FCFF FY31 x (1+g) / (WACC - g)", f"={F}G{fr['fcff']}*(1+TermGrowth)/(WACC-TermGrowth)", chk=kd["terminal_value"])
    line("dcf.pv_tv", "PV of terminal value", f"=C{d['dcf.tv']}*(1+WACC)^(-TVPeriod)", chk=kd["pv_terminal_value"])
    line("dcf.ev", "Kenya enterprise value", f"=C{d['dcf.sum_pv']}+C{d['dcf.pv_tv']}", bold=True, chk=kd["ev"], nm="KenyaEV", fill=KEY_FILL)
    line("dcf.tv_share", "Terminal value share of EV", f"=C{d['dcf.pv_tv']}/KenyaEV", PCT, chk=kd["tv_share_of_ev"])
    line("dcf.exit_mult", "Implied exit EV/EBITDA (TV / FY31 EBITDA)", f"=C{d['dcf.tv']}/{F}G{fr['ebitda']}", MULT, chk=kd["implied_exit_ev_ebitda"],
         note="Sanity check against peer trailing EV/EBITDA of 5.02x-7.05x")
    r += 1
    section(ws, r, "Sum-of-the-parts bridge to equity value"); r += 1
    line("bridge.kenya_ev", "Kenya enterprise value", "=KenyaEV", chk=br["kenya_ev"])
    line("bridge.kenya_nd", "less Kenya net debt (incl. leases & licence payables)", "=-KenyaND", chk=-br["kenya_net_debt"])
    line("bridge.kenya_equity", "Kenya equity value", f"=C{r - 2}+C{r - 1}", bold=True, chk=br["kenya_equity"])
    line("bridge.eth_ev", "Ethiopia enterprise value (100%, active scenario)", "=EthEV", chk=br["ethiopia_ev_100"])
    line("bridge.eth_nd", "less Ethiopia & holdco net debt", "=-EthND", chk=-br["ethiopia_net_debt"])
    line("bridge.eth_eq", "Ethiopia equity value, 100% (floored at zero)", "=EthEq100", chk=br["ethiopia_equity_100"],
         note="Limited liability. Disclosed parental guarantees cover STE's network vendors (AR note 32 xi), not its bank debt")
    line("bridge.eth_nci", "less non-controlling interests (45.91%)", "=-EthNCI", chk=-br["ethiopia_nci"])
    line("bridge.eth_scom", "Safaricom's share of Ethiopia", "=EthScom", bold=True, chk=br["ethiopia_scom_share"])
    line("bridge.assoc", "plus associates & joint venture (book)", "=Assoc", chk=br["associates"])
    line("bridge.equity", "Equity value attributable to Safaricom shareholders",
         f"=C{d['bridge.kenya_equity']}+C{d['bridge.eth_scom']}+C{d['bridge.assoc']}", bold=True, chk=br["equity_value"], nm="EquityValue", fill=KEY_FILL)
    line("bridge.shares", "Shares in issue (m)", "=Shares", '#,##0.000', chk=br["shares_m"])
    line("bridge.target_price", "TARGET PRICE (KES per share)", "=EquityValue/Shares", KES, bold=True, chk=br["target_price"], nm="TargetPrice", fill=KEY_FILL)
    line("bridge.price", "Current share price (29 Dec 2026)", "=SharePrice", KES, chk=br["share_price"])
    line("bridge.upside", "Upside / (downside)", "=TargetPrice/SharePrice-1", PCT, bold=True, chk=br["upside"], nm="Upside")
    line("bridge.rating", "Rating", '=IF(Upside>BuyAbove,"BUY",IF(Upside<SellBelow,"SELL","HOLD"))', None, bold=True, chk=br["rating"], nm="Rating", fill=KEY_FILL)
    r += 1
    section(ws, r, "The same bridge written the 'group' way (must equal the line above)"); r += 1
    line("bridge.group_ev", "Group EV (Kenya + Ethiopia 100%)", "=KenyaEV+EthEV", chk=br["group_ev"])
    line("bridge.g_nd", "less Group net debt", "=-GroupND", chk=-br["group_net_debt"])
    line("bridge.floor", "plus Ethiopia debt not borne by Safaricom (if EV < debt)", "=MAX(0,EthND-EthEV)", chk=br["ethiopia_floor_adjustment"])
    line("bridge.g_nci", "less NCI", "=-EthNCI")
    line("bridge.g_assoc", "plus associates", "=Assoc")
    line("bridge.g_equity", "Equity value", f"=SUM(C{d['bridge.group_ev']}:C{r - 1})", bold=True, chk=br["equity_value"])
    line("bridge.g_check", "Difference to bridge above (should be 0)", f"=ROUND(C{r - 1}-EquityValue,6)", KESM)
    r += 1
    section(ws, r, "Ethiopia treatment: target price under each scenario"); r += 1
    ep = res["ethiopia_prices"]
    line("eth_price.zero", "Ethiopia at zero", "=(KenyaEV-KenyaND+Assoc)/Shares", KES, chk=ep["zero"])
    line("eth_price.bear", "Ethiopia bear", "=(KenyaEV-KenyaND+Assoc+EthScomBear)/Shares", KES, chk=ep["bear"])
    line("eth_price.base", "Ethiopia base", "=(KenyaEV-KenyaND+Assoc+EthScomBase)/Shares", KES, chk=ep["base"])
    line("eth_price.bull", "Ethiopia bull", "=(KenyaEV-KenyaND+Assoc+EthScomBull)/Shares", KES, chk=ep["bull"])
    bk.name("PriceEthZero", ws, f"C{d['eth_price.zero']}")
    bk.name("PriceEthBull", ws, f"C{d['eth_price.bull']}")
    ws.freeze_panes = "C5"
    return ws


def fill_wacc_prices(bk: Book, res: dict):
    ws = bk.wb["WACC"]
    alt = {a["method"]: a for a in res["wacc_alternatives"]}
    for m, r in bk._alt_rows.items():
        fx(ws, f"D{r}", price_formula(f"$C${r}", "TermGrowth"), KES, bold=(m == "damodaran"))
        bk.check(f"wacc_alt.{m}.target_price", ws, f"D{r}", alt[m]["target_price"])


def build_sensitivity(bk: Book, res: dict):
    ws = bk.sheet("Sensitivity")
    title(ws, "Sensitivity of the target price (KES per share)",
          "Every cell is a full re-valuation (closed-form formula). Ethiopia held at the active scenario. Centre cell = base case.")
    widths(ws, {"A": 30, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 50})
    s = res["sensitivity"]
    r = 4
    section(ws, r, "WACC (rows) x terminal growth (columns)"); r += 1
    put(ws, f"A{r}", "Step (pp) ->", font=SUB)
    put(ws, f"B{r}", "WACC \\ g", bold=True)
    for j, st in enumerate(WACC_STEPS):
        col = get_column_letter(3 + j)
        inp(ws, f"{col}{r - 0}", st, PCT)
    step_row = r
    r += 1
    put(ws, f"B{r}", "", bold=True)
    for j in range(5):
        col = get_column_letter(3 + j)
        fx(ws, f"{col}{r}", f"=TermGrowth+{col}{step_row}", PCT, bold=True)
    g_row = r
    r += 1
    inner = []
    for i_, st in enumerate(WACC_STEPS):
        inp(ws, f"A{r}", st, PCT)
        fx(ws, f"B{r}", f"=WACC+A{r}", PCT2, bold=True)
        for j in range(5):
            col = get_column_letter(3 + j)
            fx(ws, f"{col}{r}", price_formula(f"$B{r}", f"{col}${g_row}"), KES,
               fill=KEY_FILL if (i_ == 2 and j == 2) else None)
            bk.check(f"sens.wg.{i_}.{j}", ws, f"{col}{r}", s["wacc_x_g"][i_][j])
            if i_ in (1, 2, 3) and j in (1, 2, 3):
                inner.append(f"{col}{r}")
        r += 1
    r += 1
    put(ws, f"A{r}", "DCF range used in the football field (WACC ±1pp, g ±1pp)")
    fx(ws, f"C{r}", f"=MIN({','.join(inner)})", KES, bold=True)
    fx(ws, f"D{r}", f"=MAX({','.join(inner)})", KES, bold=True)
    bk.name("DCFLow", ws, f"C{r}"); bk.name("DCFHigh", ws, f"D{r}")
    bk.check("sens.dcf_low", ws, f"C{r}", s["dcf_range"][0])
    bk.check("sens.dcf_high", ws, f"D{r}", s["dcf_range"][1])
    r += 3
    section(ws, r, "Kenya EBIT margin FY28-FY31 (rows) x WACC (columns)"); r += 1
    put(ws, f"B{r}", "Margin \\ WACC", bold=True)
    for j in range(5):
        col = get_column_letter(3 + j)
        fx(ws, f"{col}{r}", f"=WACC+{col}{step_row}", PCT2, bold=True)
    w_row = r
    r += 1
    for i_, st in enumerate(WACC_STEPS):
        inp(ws, f"A{r}", st, PCT)
        fx(ws, f"B{r}", f"=Assumptions!D{bk._arows['k_margin']}+A{r}", PCT, bold=True)
        for j in range(5):
            col = get_column_letter(3 + j)
            fx(ws, f"{col}{r}", price_formula(f"{col}${w_row}", "TermGrowth", f"$B{r}"), KES,
               fill=KEY_FILL if (i_ == 2 and j == 2) else None)
            bk.check(f"sens.mw.{i_}.{j}", ws, f"{col}{r}", s["margin_x_wacc"][i_][j])
        r += 1
    put(ws, f"A{r + 1}", "Column A holds the steps (blue) added to the base WACC / growth / FY28 margin.", font=SUB)
    return ws


def build_ddm(bk: Book, res: dict):
    ws = bk.sheet("DDM")
    title(ws, "Dividend discount model (cross-check)",
          "DPS = EPS x payout. Discounted at the cost of equity. Lower than the DCF because a 80% payout leaves cash in the business.")
    widths(ws, {"A": 46, "B": 6, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 40})
    dd = res["ddm"]
    header(ws, 4, ["", "", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E", ""])
    put(ws, "A5", "DPS (KES)")
    put(ws, "A6", "Time received (years)")
    put(ws, "A7", "PV at cost of equity")
    for j, c in enumerate(YCOLS):
        fx(ws, f"{c}5", f"=Forecast!{c}{bk._frows['g_dps']}", KES)
        fx(ws, f"{c}6", "=DDMFirst" if j == 0 else f"={YCOLS[j - 1]}6+1", YRS)
        fx(ws, f"{c}7", f"={c}5*(1+KeSel)^(-{c}6)", KES)
        bk.check(f"ddm.pv.{j}", ws, f"{c}7", dd["pv_dps"][j])
    put(ws, "A9", "Terminal value = DPS FY31 x (1+g) / (Ke - g)"); fx(ws, "C9", "=G5*(1+TermGrowth)/(KeSel-TermGrowth)", KES)
    put(ws, "A10", "PV of terminal value"); fx(ws, "C10", "=C9*(1+KeSel)^(-G6)", KES)
    put(ws, "A11", "DDM value per share (KES)", bold=True); fx(ws, "C11", "=SUM(C7:G7)+C10", KES, bold=True)
    bk.name("DDMValue", ws, "C11")
    bk.check("ddm.value", ws, "C11", dd["value"])

    def ddm_at(ke, g):
        return f"=SUMPRODUCT($C$5:$G$5,(1+{ke})^(-$C$6:$G$6))+$G$5*(1+{g})/({ke}-{g})*(1+{ke})^(-$G$6)"

    put(ws, "A12", "Low (Ke +1pp, g -1pp)"); fx(ws, "C12", ddm_at("(KeSel+0.01)", "(TermGrowth-0.01)"), KES)
    put(ws, "A13", "High (Ke -1pp, g +1pp)"); fx(ws, "C13", ddm_at("(KeSel-0.01)", "(TermGrowth+0.01)"), KES)
    bk.name("DDMLow", ws, "C12"); bk.name("DDMHigh", ws, "C13")
    bk.check("ddm.low", ws, "C12", res["ddm_range"][0])
    bk.check("ddm.high", ws, "C13", res["ddm_range"][1])
    return ws


def build_football(bk: Book, res: dict):
    ws = bk.sheet("Football Field")
    title(ws, "Football field (KES per share)", "Bars run from low to high; the marker column is the point estimate. Current price 33.55.")
    widths(ws, {"A": 40, "B": 12, "C": 12, "D": 12, "E": 12})
    header(ws, 4, ["Method", "Low", "Range (high - low)", "High", "Point"])
    ff = res["football_field"]
    spec = [
        ("DCFLow", "DCFHigh", "TargetPrice"),
        ("PriceEthZero", "PriceEthBull", "TargetPrice"),
        ("CompsLow", "CompsHigh", "CompsMid"),
        ("DDMLow", "DDMHigh", "DDMValue"),
        ("Wk52Low", "Wk52High", "SharePrice"),
        ("RockTP", "ConsHigh", "ConsMean"),
    ]
    r = 5
    for row, (lo, hi, mk) in zip(ff, spec):
        put(ws, f"A{r}", row["label"])
        fx(ws, f"B{r}", f"={lo}", KES)
        fx(ws, f"C{r}", f"=D{r}-B{r}", KES)
        fx(ws, f"D{r}", f"={hi}", KES)
        fx(ws, f"E{r}", f"={mk}", KES)
        bk.check(f"ff.{r - 5}.low", ws, f"B{r}", row["low"])
        bk.check(f"ff.{r - 5}.high", ws, f"D{r}", row["high"])
        r += 1
    put(ws, f"A{r + 1}", "Current share price"); fx(ws, f"B{r + 1}", "=SharePrice", KES)
    put(ws, f"A{r + 2}", "Our target price"); fx(ws, f"B{r + 2}", "=TargetPrice", KES, bold=True)

    ch = BarChart()
    ch.type = "bar"
    ch.grouping = "stacked"
    ch.overlap = 100
    ch.gapWidth = 60
    ch.title = "Safaricom valuation range (KES/share) - current price 33.55"
    ch.title.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.y_axis.number_format = "0"
    ch.y_axis.scaling.min = 15
    ch.y_axis.scaling.max = 60
    ch.y_axis.majorGridlines = None
    cats = Reference(ws, min_col=1, min_row=5, max_row=r - 1)
    base = Reference(ws, min_col=2, min_row=4, max_row=r - 1)
    rng = Reference(ws, min_col=3, min_row=4, max_row=r - 1)
    ch.add_data(base, titles_from_data=True)
    ch.add_data(rng, titles_from_data=True)
    ch.set_categories(cats)
    ch.series[0].graphicalProperties.noFill = True
    ch.series[0].graphicalProperties.line.noFill = True
    ch.series[1].graphicalProperties.solidFill = "0F5C55"
    ch.series[1].dLbls = None
    ch.legend = None
    ch.x_axis.scaling.orientation = "maxMin"
    ch.y_axis.crosses = "max"
    ch.height = 9
    ch.width = 20
    ws.add_chart(ch, "G4")
    return ws


def build_cover(bk: Book, res: dict):
    ws = bk.wb["Cover"]
    widths(ws, {"A": 3, "B": 44, "C": 18, "D": 60})
    ws["B2"].value = "Safaricom PLC (NSE: SCOM) - equity valuation model"
    ws["B2"].font = Font(name="Calibri", size=18, bold=True, color="0F5C55")
    ws["B3"].value = "Blessed Masai · independent student project · prices as at 29 Dec 2026 · valuation date 31 Dec 2026"
    ws["B3"].font = SUB
    r = 5
    header(ws, r, ["", "Key output", "Value", "Where it comes from"]); r += 1
    for lab, f, fmt, src in [
        ("Rating", "=Rating", None, "DCF!  (Buy > +15%, Sell < -10%)"),
        ("Target price (KES)", "=TargetPrice", KES, "DCF! sum-of-the-parts bridge"),
        ("Current price (KES, 29 Dec 2026)", "=SharePrice", KES, "Assumptions!"),
        ("Upside / (downside)", "=Upside", PCT, ""),
        ("WACC (Kenya)", "=WACC", PCT2, "WACC!"),
        ("Cost of equity", "=KeSel", PCT2, "WACC!"),
        ("Terminal growth", "=TermGrowth", PCT, "Assumptions!"),
        ("Kenya enterprise value (KES m)", "=KenyaEV", KESM, "DCF!"),
        ("Equity value (KES m)", "=EquityValue", KESM, "DCF!"),
        ("Market capitalisation (KES m)", "=MktCap", KESM, "WACC!"),
        ("Ethiopia scenario in use (1 bear, 2 base, 3 bull)", "=EthScenario", '0', "Assumptions!"),
        ("DCF range, WACC ±1pp & g ±1pp (low)", "=DCFLow", KES, "Sensitivity!"),
        ("DCF range (high)", "=DCFHigh", KES, "Sensitivity!"),
        ("Comps range (low)", "=CompsLow", KES, "Comps!"),
        ("Comps range (high)", "=CompsHigh", KES, "Comps!"),
        ("Dividend discount model (KES)", "=DDMValue", KES, "DDM!"),
    ]:
        put(ws, f"B{r}", lab)
        fx(ws, f"C{r}", f, fmt, bold=lab.startswith(("Rating", "Target")), fill=KEY_FILL if lab.startswith(("Rating", "Target")) else None)
        put(ws, f"D{r}", src, font=SUB)
        r += 1
    r += 1
    for text, font in [
        ("How to use", BOLD),
        ("Change any blue cell on the Assumptions sheet (or the peer multiples on Comps). Every other number is a formula.", BLACK),
        ("Try: Assumptions!KeMethod = 1 (no extra country premium), EthScenario = 3 (bull), or a different terminal growth.", BLACK),
        ("Colour code: blue = typed input; black = formula; shaded = key output.", BLACK),
        ("Money in KES millions unless marked KES (per share). Years end 31 March (FY2027 = Apr 2026 - Mar 2027).", BLACK),
        ("", BLACK),
        ("Independent student project for learning purposes. Not investment advice. Not affiliated with Safaricom.", SUB),
        ("Live demo: https://blessedmasai-safaricom-valuation.vercel.app   Code: https://github.com/Bless4x/safaricom-equity-valuation", SUB),
    ]:
        ws[f"B{r}"].value = text
        ws[f"B{r}"].font = font
        r += 1
    return ws


def build_sources(bk: Book):
    ws = bk.sheet("Sources")
    title(ws, "Sources", "Company documents (s-ids) and market data (m-ids). Page references for each figure are in data/financials.json.")
    widths(ws, {"A": 8, "B": 80, "C": 100, "D": 12})
    header(ws, 4, ["Id", "Document", "URL", "Accessed"])
    r = 5
    for s in data.financials()["sources"] + data.market()["sources"]:
        put(ws, f"A{r}", s["id"]); put(ws, f"B{r}", s["title"]); put(ws, f"C{r}", s["url"]); put(ws, f"D{r}", s["accessed"])
        r += 1
    r += 1
    put(ws, f"A{r}", "Note", bold=True); r += 1
    for t in ["Extra figures from these documents (ownership of Ethiopia, Kenya vs Group net debt, Kenya finance cost) are in data/supplementary.json with page references.",
              "Peer multiples are StockAnalysis' own calculations (trailing EBITDA); they are not company-reported.",
              "Analyst targets are shown for context only; they are not inputs to the target price."]:
        put(ws, f"B{r}", t); r += 1
    return ws


def build(path, res: dict) -> dict:
    bk = Book()
    bk._alt_rows = {}
    bk.sheet("Cover")
    hws, hrows = build_historicals(bk)
    bk._hrows = hrows
    aws, arows = build_assumptions(bk, res, hrows)
    bk._arows = arows
    # sheets that reference each other's rows are built in dependency order, then re-ordered
    build_wacc(bk, res)
    # Forecast needs Ethiopia's active rows; Ethiopia needs DCF period rows. Reserve them:
    bk._drows = {"per": 5}          # DCF period row (fixed layout, asserted below)
    bk._erows = {}
    eth_ws = build_ethiopia(bk, res, arows)
    fws = build_forecast(bk, res, arows)
    dws = build_dcf(bk, res)
    assert bk._drows["per"] == 5, "DCF layout changed: update the reserved period row"
    build_comps(bk, res)
    fill_wacc_prices(bk, res)
    build_sensitivity(bk, res)
    build_ddm(bk, res)
    build_football(bk, res)
    build_ratios(bk, hrows, res)
    build_sources(bk)
    build_cover(bk, res)
    order = ["Cover", "Assumptions", "Historicals", "Ratios", "Forecast", "WACC", "DCF", "Ethiopia", "Sensitivity",
             "Comps", "DDM", "Football Field", "Sources"]
    bk.wb._sheets = [bk.wb[n] for n in order]
    bk.wb.active = 0
    # headline checks
    w, br = res["wacc"], res["bridge"]
    bk.check("headline.wacc", bk.wb["WACC"], _addr(bk, "WACC"), w["wacc"])
    bk.check("headline.target_price", bk.wb["DCF"], _addr(bk, "TargetPrice"), br["target_price"])
    bk.check("headline.kenya_ev", bk.wb["DCF"], _addr(bk, "KenyaEV"), res["kenya_dcf"]["ev"])
    bk.wb.calculation.fullCalcOnLoad = True
    bk.wb.save(path)
    return bk.checks


def _addr(bk: Book, name: str) -> str:
    ref = bk.wb.defined_names[name].attr_text
    return ref.split("!")[1].replace("$", "")
