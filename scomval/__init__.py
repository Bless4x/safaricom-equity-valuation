"""scomval: an equity valuation of Safaricom PLC (NSE: SCOM).

Modules
-------
data         load the sourced JSON files in data/
assumptions  every forecast and valuation assumption, with its reasoning
history      historical ratio analysis FY2022-FY2026
model        WACC, forecast, DCF (sum of the parts), comps, DDM, sensitivities
excel        builds models/Safaricom_Valuation_Model.xlsx with live formulas
excel_check  recalculates the workbook in Excel (COM) and compares with Python
charts       football field and other PNG charts
report       research note (.docx, and .pdf through Word)
export       JSON for the live demo

All money amounts are KES millions unless a name says otherwise (e.g. *_kes
for per-share values). Rates are decimals (0.125 = 12.5%).
"""

__version__ = "1.0.0"
