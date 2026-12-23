"""
Builds the next month's "Elogistics data format" file from the previous month's file + Redseer Benchmarks
(user-approved rules, 2026-12-23):
  • All players sheet: copy of last month's sheet; for players in Benchmarks
      Gross GMV = Total Sales, AOV = Total Sales / Gross Transactions, Cancellations = Cancellation Value / Total Sales,
      RVP = RVP Value / Shipped GMV, ASP = last month's ASP x (Benchmarks ASP this month / last month),
      Benchmarks ASP = Shipped GMV / Shipped Items. A metric Benchmarks lacks is carried from last month.
    Players not in Benchmarks: GMV = last month x the sector's month-on-month change (sector "Total IT" players),
      other metrics carried. Players blank last month stay blank.
  • Flipkart / Amazon tabs: new month column from Benchmarks categories
      GMV = Total Sales, Shipped GMV, Units = Shipped Items, ASP = Shipped GMV / Units, Cancellation = 1 - Shipped / Gross,
      AOV = last month's AOV x ASP change, Orders = GMV / AOV, RVP% = last month x player RVP-rate change.
Hidden, separate Excel; works on a copy; only its own Excel process is stopped.

Usage: python -I build_input_from_benchmarks.py <prev input.xlsx> <out.xlsx> <prevLabel> <label> <bench.json> <cat.json>
"""
import json
import os
import shutil
import subprocess
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from build_month_workbooks import col_letter, norm, put, retry  # noqa: E402

import pythoncom  # noqa: E402
import win32com.client as win32  # noqa: E402

SECTOR = {
    "apollo 247": "ePharma", "1mg": "ePharma", "pharmeasy": "ePharma", "netmeds": "ePharma", "flipkart health+": "ePharma",
    "other epharma": "ePharma",
    "croma": "ElectronicsMobiles", "reliance digital": "ElectronicsMobiles", "jiomart electronics": "ElectronicsMobiles",
    "other traditional electronics + mobiles": "ElectronicsMobiles",
    "realme": "Mobiles", "mi.com": "Mobiles",
    "other d2c bpc": "BPC", "other traditional bpc": "BPC",
    "other d2c fashion": "Fashion", "other traditional fashion": "Fashion",
    "other d2c h&f": "H&F", "other babycare": "Babycare",
}
ALIAS = {"nykaa bpc": "Nykaa BPC"}
TAB_ROWS = {  # block title row offsets in the Flipkart / Amazon tabs
    "gmv": "category gross gmv", "cancel": "category cancellations", "sg": "category shipped gmv", "aov": "aov",
    "orders": "orders (mn)", "asp": "category asp", "units": "category units", "rvp": "rvp%",
}


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def main(prev_file, out, prev, lab, bench_path, cat_path):
    B = json.load(open(bench_path, encoding="utf-8"))
    K = json.load(open(cat_path, encoding="utf-8"))
    pm = {"Oct'26": "2026-10", "Nov'26": "2026-11"}
    mo, mn = pm[prev], pm[lab]
    shutil.copyfile(prev_file, out)
    report = {"players": {}, "flipkart_amazon": {}, "notes": []}
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    import win32process
    pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        wb = xl.Workbooks.Open(os.path.abspath(out), 0)
        src = wb.Worksheets(f"All players- {prev}")
        before = {s.Name for s in wb.Sheets}
        retry(lambda: src.Copy(src))
        ws = next(s for s in wb.Sheets if s.Name not in before)
        ws.Name = f"All players- {lab}"
        # last month's linked cells → values, so the new sheet never points at colleagues' files
        rng = ws.Range("A1:BZ60")
        put(rng, "Value2", rng.Value2)
        head = [str(v or "").strip() for v in ws.Range("A3:BZ3").Value[0]]
        prevv = src.Range("A1:BZ10").Value2
        for ci, name in enumerate(head):
            if ci < 4 or not name:
                continue
            key = ALIAS.get(name.lower(), name)
            bk = next((k for k in B if k.lower() == key.lower()), None)
            col = col_letter(ci + 1)
            old = [num(prevv[r][ci]) for r in range(3, 8)]  # rows 4..8: GMV AOV ASP Cancel RVP
            if old[0] is None:
                report["players"][name] = "blank last month - left blank"
                continue
            new = list(old)
            how = ""
            if bk and B[bk].get(mn) and num(B[bk][mn][0]) not in (None, 0):
                ts, gt, sg, si, cv, rv = B[bk][mn]
                o = B[bk][mo]
                new[0] = ts
                if num(gt):
                    new[1] = ts * 1e7 / gt
                if num(sg) and num(si) and num(o[2]) and num(o[3]) and old[2] is not None:
                    new[2] = old[2] * ((sg / si) / (o[2] / o[3]))
                if num(cv) is not None and ts:
                    new[3] = cv / ts
                if num(rv) is not None and num(sg):
                    new[4] = rv / sg
                how = "Benchmarks"
            else:
                sec = SECTOR.get(name.lower())
                if sec is None:
                    report["players"][name] = "no Benchmarks data and no sector rule - carried"
                    continue
                f = K["sector_factor"][sec]
                new[0] = old[0] * f
                how = f"{prev} x {sec} change {f:.3f}"
            for r, v in zip(range(4, 9), new):
                if v is not None:
                    put(ws.Range(f"{col}{r}"), "Value2", v)
            report["players"][name] = {"how": how, "gmv": [old[0], new[0]], "aov": [old[1], new[1]], "asp": [old[2], new[2]],
                                       "cancel": [old[3], new[3]], "rvp": [old[4], new[4]]}
        # Flipkart / Amazon category tabs
        for tab in ("Flipkart", "Amazon"):
            t = wb.Worksheets(tab)
            hdr = t.Range("A4:BZ4").Value[0]
            pc = next(i + 1 for i, v in enumerate(hdr) if norm(v) == norm(prev))
            nc = pc + 1
            if norm(t.Range(f"{col_letter(nc)}4").Text) != norm(lab):
                retry(lambda: t.Columns(nc).Insert())
                for r in range(1, 140):
                    s = t.Range(f"{col_letter(pc)}{r}")
                    f = s.Formula2R1C1
                    if f not in (None, ""):
                        put(t.Range(f"{col_letter(nc)}{r}"), "Formula2R1C1", f)
                        put(t.Range(f"{col_letter(nc)}{r}"), "NumberFormat", s.NumberFormat)
                put(t.Range(f"{col_letter(nc)}4"), "Value2", lab)
            # locate blocks
            blocks, cur = {}, None
            for r in range(4, 100):
                label = str(t.Range(f"B{r}").Value2 or "").strip()
                low = label.lower()
                hit = next((k for k, v in TAB_ROWS.items() if low.startswith(v)), None)
                if hit and t.Range(f"{col_letter(pc)}{r}").Text.strip():
                    cur = hit
                    blocks[cur] = {}
                    continue
                if cur and label and not low.startswith("total"):
                    blocks[cur][label] = r
            cats = K[tab]
            ov = K["overall_rvp"][tab]
            rvp_f = (ov[mn][0] / ov[mn][1]) / (ov[mo][0] / ov[mo][1])
            P, N = col_letter(pc), col_letter(nc)
            rows = {}
            for cat, d in cats.items():
                ts, sg, un = d[mn]
                tso, sgo, uno = d[mo]
                asp = sg / un * 10
                aspo = sgo / uno * 10

                def prevval(block):
                    r = blocks[block].get(cat)
                    return (r, num(t.Range(f"{P}{r}").Value2)) if r else (None, None)
                vals = {"gmv": ts, "sg": sg, "units": un, "asp": asp, "cancel": 1 - sg / ts}
                r_aov, aov_o = prevval("aov")
                if aov_o:
                    vals["aov"] = aov_o * asp / aspo
                    vals["orders"] = ts * 10 / vals["aov"]
                r_rvp, rvp_o = prevval("rvp")
                if rvp_o is not None:
                    vals["rvp"] = rvp_o * rvp_f
                for block, v in vals.items():
                    r = blocks.get(block, {}).get(cat)
                    if r:
                        put(t.Range(f"{N}{r}"), "Value2", v)
                rows[cat] = {k: round(v, 4) for k, v in vals.items()}
            report["flipkart_amazon"][tab] = {"rvp_change": rvp_f, "categories": rows}
        retry(lambda: xl.CalculateFull())
        for tab in ("Flipkart", "Amazon"):
            t = wb.Worksheets(tab)
            hdr = t.Range("A4:BZ4").Value[0]
            nc = next(i + 1 for i, v in enumerate(hdr) if norm(v) == norm(lab))
            tot = {}
            for r in range(4, 100):
                if str(t.Range(f"B{r}").Value2 or "").strip().lower().startswith("total ex grocery"):
                    tot[r] = t.Range(f"{col_letter(nc)}{r}").Value2
            report["flipkart_amazon"][tab]["totals_ex_grocery"] = tot
        ws.Activate()
        wb.Save()
        wb.Close(False)
    finally:
        try:
            xl.Quit()
        except Exception:
            pass
        del xl
        pythoncom.CoUninitialize()
        time.sleep(1.5)
        subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True)
    print(json.dumps({"ok": True, "out": out, "report": report}, default=str))


if __name__ == "__main__":
    try:
        main(*sys.argv[1:7])
    except Exception as e:
        import traceback
        print(json.dumps({"ok": False, "error": f"{type(e).__name__}: {e}", "tb": traceback.format_exc()[-1500:]}))
        sys.exit(1)
