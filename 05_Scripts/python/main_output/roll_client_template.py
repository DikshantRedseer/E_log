"""
Rolls the client-file template (WF_Bluedart_<Mon'YY> VF_hu.xlsx) forward one month, as an analyst would:
  • every *_formatted player sheet and the Market Share Dashboard get the new month's column
    (previous month's formulas filled one column right, so master links move to the new month);
  • "Demand Side Dashboard- <prev>" / "Supply Side Dashboard- <prev>" are copied to the new month,
    their references to the player sheets moved one column right; the previous month's dashboards are hidden.
Hidden, separate Excel instance; works on a copy.

Usage: python -I roll_client_template.py <template_in> <template_out> <prevLabel> <label>
"""
import json
import os
import re
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_month_workbooks import C, col_letter, norm, put, retry, text  # noqa: E402

import pythoncom  # noqa: E402
import win32com.client as win32  # noqa: E402

XL_HIDDEN = 0  # xlSheetHidden


def col_num(s):
    n = 0
    for ch in s:
        n = n * 26 + ord(ch) - 64
    return n


def fill_right(ws, c, last_row):
    a, b = col_letter(c), col_letter(c + 1)
    n = 0
    for r in range(1, last_row + 1):
        src, dst = ws.Range(f"{a}{r}"), ws.Range(f"{b}{r}")
        try:
            if src.MergeCells or dst.MergeCells:
                continue
            f = src.Formula2R1C1
            if f in (None, ""):
                continue
            put(dst, "Formula2R1C1", f)
            put(dst, "NumberFormat", src.NumberFormat)
            n += 1
        except Exception:
            pass
    try:
        keep = ws.Range(f"{b}1:{b}{last_row}").Formula2R1C1
        ws.Range(f"{a}1:{a}{last_row}").Copy(ws.Range(f"{b}1:{b}{last_row}"))  # direct copy (no clipboard)
        ws.Range(f"{b}1:{b}{last_row}").Formula2R1C1 = keep  # keep the filled-right contents
    except Exception:
        pass
    ws.Columns(c + 1).ColumnWidth = ws.Columns(c).ColumnWidth
    return n


def main(src, out, prev, lab):
    shutil.copyfile(src, out)
    log = []
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    own_pid = None
    try:
        import win32process
        own_pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    except Exception:
        pass
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        xl.ScreenUpdating = False
        wb = xl.Workbooks.Open(os.path.abspath(out), 0)
        moved = {}  # sheet → (prev col, new col)
        for ws in list(wb.Worksheets):
            name = ws.Name
            if not (name.endswith("_formatted") or name == "Market Share Dashboard"):
                continue
            used = ws.UsedRange
            last_row = used.Row + used.Rows.Count - 1
            last_col = used.Column + used.Columns.Count - 1
            hit = None
            for hr in (1, 2, 3, 4):
                vals = ws.Range(f"A{hr}:{col_letter(last_col)}{hr}").Value[0]
                cols = [i + 1 for i, v in enumerate(vals) if norm(v) == norm(prev)]
                if cols:
                    hit = cols[-1]
                    break
            if not hit:
                log.append(f"{name}: no {prev} column, skipped")
                continue
            nxt = ws.Range(f"{col_letter(hit + 1)}{hr}").Text
            if norm(nxt) == norm(lab):
                log.append(f"{name}: already has {lab}")
                continue
            if text(nxt):
                retry(lambda: ws.Range(f"{col_letter(hit + 1)}:{col_letter(hit + 1)}").EntireColumn.Insert())
            n = fill_right(ws, hit, last_row)
            moved[name] = (hit, hit + 1)
            log.append(f"{name}: {lab} in {col_letter(hit + 1)} ({n} cells)")

        ref = re.compile(r"((?:'[^']*_formatted'|[A-Za-z][\w\- ]*_formatted)!\$?)([A-Z]{1,3})(\$?\d+)")

        def shift(f):
            def sub(m):
                sheet = m.group(1).split("!")[0].strip("'")
                if sheet in moved and col_num(m.group(2)) == moved[sheet][0]:
                    return f"{m.group(1)}{col_letter(moved[sheet][1])}{m.group(3)}"
                return m.group(0)
            return ref.sub(sub, f)

        for kind in ("Demand Side Dashboard", "Supply Side Dashboard"):
            old = next((s for s in wb.Worksheets if norm(s.Name).replace(" ", "") == norm(f"{kind}- {prev}").replace(" ", "")), None)
            if old is None:
                log.append(f"{kind}- {prev} not found")
                continue
            new_name = f"{kind}- {lab}"
            if any(s.Name == new_name for s in wb.Worksheets):
                log.append(f"{new_name} exists")
                continue
            before = {s.Name for s in wb.Sheets}
            retry(lambda: old.Copy(old))  # new month sheet goes just before the old one
            ws = next(s for s in wb.Sheets if s.Name not in before)  # the copy Excel just made
            ws.Name = new_name
            used = ws.UsedRange
            n = 0
            for r in range(1, used.Row + used.Rows.Count):
                for c in range(1, used.Column + used.Columns.Count):
                    cell = C(ws, r, c)
                    f = cell.Formula2
                    if isinstance(f, str) and f.startswith("="):
                        g = shift(f)
                        if g != f:
                            put(cell, "Formula2", g)
                            n += 1
                    elif isinstance(f, str) and prev in f:
                        put(cell, "Value2", f.replace(prev, lab))
            old.Visible = XL_HIDDEN
            log.append(f"{new_name}: {n} references moved to {lab}; {old.Name} hidden")
        retry(lambda: xl.CalculateFull())
        wb.Save()
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass
        del xl
        pythoncom.CoUninitialize()
        if own_pid:
            import subprocess
            import time
            time.sleep(1.5)
            subprocess.run(["taskkill", "/PID", str(own_pid), "/F"], capture_output=True)
    print(json.dumps({"ok": True, "out": out, "log": log}))


if __name__ == "__main__":
    try:
        main(*sys.argv[1:5])
    except Exception as e:
        print(json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}"}))
        sys.exit(1)
