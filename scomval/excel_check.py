"""Recalculate the workbook in Microsoft Excel (COM) and compare it with Python.

Only works on Windows with Excel installed (pywin32). Excel's COM server can
be flaky, so the whole open-calculate-read cycle is retried once.
"""
from __future__ import annotations

import time
from pathlib import Path

EXCEL_ERRORS = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
                -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!"}


def excel_available() -> bool:
    try:
        import win32com.client  # noqa: F401
    except Exception:
        return False
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Excel.Application")
        return True
    except Exception:
        return False


def _tolerance(key: str, expected: float) -> float:
    # per-share values and ratios: a hundredth of a cent is plenty; KES m: 1e-6 relative
    return max(1e-6, abs(expected) * 1e-9)


def recalc_and_compare(path: str | Path, checks: dict, save: bool = True) -> dict:
    import pythoncom
    import win32com.client

    path = str(Path(path).resolve())
    last_err = None
    for attempt in (1, 2):
        xl = wb = None
        try:
            pythoncom.CoInitialize()
            xl = win32com.client.DispatchEx("Excel.Application")
            xl.Visible = False
            xl.DisplayAlerts = False
            wb = xl.Workbooks.Open(path)
            xl.CalculateFull()
            sheets = {}
            rows = []
            for key, (sheet, cell, expected) in checks.items():
                ws = sheets.setdefault(sheet, wb.Worksheets(sheet))
                got = ws.Range(cell).Value
                rows.append((key, sheet, cell, expected, got))
            if save:
                wb.Save()
            wb.Close(SaveChanges=False)
            wb = None
            xl.Quit()
            xl = None
            break
        except Exception as e:  # pragma: no cover - depends on Excel
            last_err = e
            try:
                if wb is not None:
                    wb.Close(SaveChanges=False)
                if xl is not None:
                    xl.Quit()
            except Exception:
                pass
            if attempt == 2:
                raise RuntimeError(f"Excel COM failed twice: {last_err}") from last_err
            time.sleep(3)
        finally:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    failures = []
    max_diff = {}
    for key, sheet, cell, expected, got in rows:
        group = key.split(".")[0]
        if isinstance(expected, str):
            ok = got == expected
            diff = 0.0 if ok else float("inf")
        else:
            if isinstance(got, int) and got in EXCEL_ERRORS:
                ok, diff = False, float("inf")
                got = EXCEL_ERRORS[got]
            elif got is None:
                ok, diff = False, float("inf")
            else:
                diff = abs(float(got) - float(expected))
                ok = diff <= _tolerance(key, float(expected))
        max_diff[group] = max(max_diff.get(group, 0.0), diff)
        if not ok:
            failures.append({"key": key, "sheet": sheet, "cell": cell, "python": expected, "excel": got})
    headline = {}
    for key, sheet, cell, expected, got in rows:
        if key.startswith("headline.") or key in ("bridge.rating", "bridge.upside", "wacc.ke", "ethiopia_rate"):
            headline[key] = {"cell": f"{sheet}!{cell}", "python": expected, "excel": got}
    return {"compared": len(rows), "failures": failures, "max_abs_diff_by_group": max_diff, "headline": headline,
            "passed": not failures}
