"""
Final client file = every sheet as plain values (like Ctrl+C → Paste Values), nothing linked.

  1. every formula on every sheet becomes its value (computed first);
  2. the very-hidden master copies used for the links are removed (unless a chart still reads them);
  3. names pointing at removed tabs and any remaining external links are removed / broken.

Usage: python -I finalize_client_file.py <client file in> <final out>
Prints one JSON line: {"ok":..., "log":[...]}
"""
import json
import re
import os
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_client_file import to_values  # noqa: E402
from build_month_workbooks import retry  # noqa: E402

import pythoncom  # noqa: E402
import win32com.client as win32  # noqa: E402

XL_VERY_HIDDEN = 2
XL_LINK_EXCEL = 1


def chart_series_formulas(wb):
    out = []
    for ws in wb.Worksheets:
        try:
            for co in ws.ChartObjects():
                for s in co.Chart.SeriesCollection():
                    try:
                        out.append(s.Formula)
                    except Exception:
                        pass
        except Exception:
            pass
    for ch in wb.Charts:
        for s in ch.SeriesCollection():
            try:
                out.append(s.Formula)
            except Exception:
                pass
    return out


def count_formulas(ws):
    try:
        return ws.UsedRange.SpecialCells(-4123).Count
    except Exception:
        return 0


def main(src, out):
    src, out = os.path.abspath(src), os.path.abspath(out)
    shutil.copyfile(src, out)
    log = []
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    pid = None
    try:
        import win32process
        pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    except Exception:
        pass
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        xl.ScreenUpdating = False
        wb = xl.Workbooks.Open(out, 0)
        xl.Calculation = -4105
        retry(lambda: xl.CalculateFull())
        xl.Calculation = -4135
        before = sum(count_formulas(ws) for ws in wb.Worksheets)
        for ws in wb.Worksheets:
            to_values(ws)
        log.append(f"formulas turned into values: {before}")

        hidden = [ws.Name for ws in wb.Worksheets if ws.Visible == XL_VERY_HIDDEN]
        series = chart_series_formulas(wb)
        def refers(name, f):  # exact sheet reference: Name! or 'Name'!
            return re.search(r"(^|[=,(])(" + re.escape(name) + r"|'" + re.escape(name.replace("'", "''")) + r"')!", f) is not None
        keep = [n for n in hidden if any(refers(n, f) for f in series)]
        for n in hidden:
            if n in keep:
                continue
            ws = wb.Worksheets(n)
            ws.Visible = -1
            retry(lambda: ws.Delete())
        log.append(f"hidden master copies removed: {len(hidden) - len(keep)}" + (f"; kept for charts: {keep}" if keep else ""))

        bad = 0
        for nm in list(wb.Names):
            try:
                ref = nm.RefersTo
            except Exception:
                ref = ""
            if "#REF!" in ref or "[" in ref:
                nm.Delete()
                bad += 1
        if bad:
            log.append(f"broken / external names removed: {bad}")
        for l in list(wb.LinkSources(XL_LINK_EXCEL) or []):
            retry(lambda: wb.BreakLink(l, XL_LINK_EXCEL))
            log.append(f"external link broken: {os.path.basename(l)}")

        left = sum(count_formulas(ws) for ws in wb.Worksheets)
        links = list(wb.LinkSources(XL_LINK_EXCEL) or [])
        if left or links:
            raise RuntimeError(f"still {left} formulas / links {links}")
        wb.Worksheets(1).Activate()
        xl.Calculation = -4105
        wb.Save()
        log.append(f"sheets in final file: {wb.Worksheets.Count}")
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass
        del xl
        pythoncom.CoUninitialize()
        if pid:
            time.sleep(1.5)
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
    print(json.dumps({"ok": True, "out": out, "log": log}))


if __name__ == "__main__":
    try:
        main(*sys.argv[1:3])
    except Exception as e:
        print(json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}"}))
        sys.exit(1)
