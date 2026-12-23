"""
Client File from a master sheet, built in a hidden, separate Excel instance (so charts, pictures and
formatting survive; the old in-browser builder made files Excel had to repair).

  1. copy the month's client template (WF_Bluedart_<Mon'YY> VF_hu.xlsx) to the output name;
  2. copy every master tab into it as values (very hidden), as the browser builder did;
  3. point the template's links to the master at those internal copies (Change Source → this file);
  4. recalculate and save.

Usage: python -I build_client_file.py <template> <master> <out>
"""
import json
import os
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_month_workbooks import put, retry  # noqa: E402

import pythoncom  # noqa: E402
import win32com.client as win32  # noqa: E402

XL_VERY_HIDDEN = 2
XL_LINK_EXCEL = 1


def to_values(ws, step=300):
    """Formulas → their values, in row blocks (one big block runs Excel out of memory)."""
    try:
        formulas = ws.UsedRange.SpecialCells(-4123)  # xlCellTypeFormulas
    except Exception:
        return  # no formulas
    used = ws.UsedRange
    r0, c0 = used.Row, used.Column
    # the real last cell (a tab's used range can run to row 1,048,576)
    last_r = ws.Cells.Find("*", ws.Cells(1, 1), -4123, 2, 1, 2)  # formulas, part, by rows, previous
    last_c = ws.Cells.Find("*", ws.Cells(1, 1), -4123, 2, 2, 2)  # by columns, previous
    if last_r is None or last_c is None:
        return
    r1, c1 = last_r.Row, last_c.Column
    for top in range(r0, r1 + 1, step):
        bottom = min(top + step - 1, r1)
        block = ws.Range(ws.Cells(top, c0), ws.Cells(bottom, c1))
        vals = block.Value2
        retry(lambda: put(block, "Value2", vals))
        # Excel re-parses written text ("4-6" becomes a date): put such text back as text
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        back = block.Value2
        if not isinstance(back, tuple):
            back = ((back,),)
        for i, (ra, rb) in enumerate(zip(vals, back)):
            for j, (x, y) in enumerate(zip(ra, rb)):
                if isinstance(x, str) and x != y:
                    cell = ws.Cells(top + i, c0 + j)
                    retry(lambda: put(cell, "Value2", "'" + x))
    del formulas


def main(template, master, out):
    template, master, out = (os.path.abspath(p) for p in (template, master, out))
    shutil.copyfile(template, out)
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
        cw = xl.Workbooks.Open(out, 0)
        xl.Calculation = -4135  # manual while copying
        mw = xl.Workbooks.Open(master, 0, True)
        master_tabs = [ws.Name for ws in mw.Worksheets]
        own = {s.Name.lower(): s for s in cw.Sheets}
        renamed = {}
        for name in master_tabs:
            s = own.get(name.lower())
            if s is not None:
                tmp = (name[:27] + "~cl")[:31]
                s.Name = tmp
                renamed[tmp] = name
        for name in master_tabs:
            src = mw.Worksheets(name)
            last = cw.Sheets(cw.Sheets.Count)
            before = {s.Name for s in cw.Sheets}
            retry(lambda: src.Copy(None, last))
            ws = next(s for s in cw.Sheets if s.Name not in before)  # the copy just made
            if ws.Name != name:
                raise RuntimeError(f"master tab {name} arrived as {ws.Name}")
            # values only: master formulas would otherwise link back to the master / Data Model
            to_values(ws)
            ws.Visible = XL_VERY_HIDDEN
        mw.Close(False)
        links = list(cw.LinkSources(XL_LINK_EXCEL) or [])
        master_links = [l for l in links if "mastersheet" in os.path.basename(l).lower()]
        for l in master_links:
            retry(lambda: cw.ChangeLink(l, out, XL_LINK_EXCEL))
        log.append(f"links to master moved inside the file: {len(master_links)}")
        # master tabs that clashed with client sheets: the copy keeps a distinct name, the client sheet gets its own back
        for tmp, name in renamed.items():
            cw.Worksheets(name).Name = (name[:21] + " (master)")[:31]
            cw.Worksheets(tmp).Name = name
        xl.Calculation = -4105
        retry(lambda: xl.CalculateFull())
        left = [l for l in (cw.LinkSources(XL_LINK_EXCEL) or []) if "mastersheet" in os.path.basename(l).lower()]
        if left:
            raise RuntimeError(f"links to the master still outside the file: {left}")
        cw.Save()
        cw.Close(False)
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
        main(*sys.argv[1:4])
    except Exception as e:
        print(json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}"}))
        sys.exit(1)
