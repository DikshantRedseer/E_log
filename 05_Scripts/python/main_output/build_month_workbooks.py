"""
Adds a new month to the Logistics Demand file and the E-Logistics Data Model, then links the
master's player totals to the new Data Model column — the same chain the team builds by hand:

  Input file → Logistics Demand (Demand_Data, Shipment Number) → Data Model
  (Demand_Shipped U 141025 → Demand_vF / Supply_vF_New) → Master Sheet.

Runs a separate, hidden Excel instance (DispatchEx) on COPIES only, so columns are inserted and
formulas move exactly as when an analyst inserts a column. Never touches files the user has open.

Usage: python -I build_month_workbooks.py spec.json   → prints a JSON result on the last line.
"""
import json
import os
import re
import shutil
import sys

import pythoncom
import win32com.client as win32
from win32com.client import constants  # noqa: F401  (keeps makepy happy when present)

XL_CALC_MANUAL = -4135
XL_CALC_AUTO = -4105

# Demand_Data blocks: Oct'26 column letter in the Oct'26 file (Jan'24 → Oct'26, 34 columns each)
# The script locates them by header text, so this list only fixes the block ORDER/names.
BLOCKS = ["GGMV", "SGMV", "AOV", "ASP", "Gross Orders", "Shipped Orders", "Cancellations", "RVP", "O2S",
          "Total", "FWD", "U2R", "Rev", "Shipped Items"]
INPUT_BLOCK_FIELDS = {"GGMV": "gmv", "AOV": "aov", "ASP": "asp", "Cancellations": "cancel", "RVP": "rvp"}

# Data Model rows (Demand_Shipped U 141025)
NAMED_ROWS = {"Meesho": 161, "Ajio": 162, "Amazon": 163, "Flipkart": 164, "Myntra": 165, "Nykaa Group": 166, "Snapdeal": 167}
SUPPLY_ROWS = {"Delhivery": 239, "Shadowfax": 240, "Xpressbees": 241, "Bluedart": 242}
CAPTIVE_ROWS = {"Ekart": 254, "ATS": 255, "Valmo": 256}

# Master tab → (Data Model sheet, row) for the total shipments link
MASTER_LINKS = {
    "Meesho": ("Demand_vF", 6), "Ajio": ("Demand_vF", 8), "Nykaa Group": ("Demand_vF", 12), "Flipkart": ("Demand_vF", 15),
    "Myntra": ("Demand_vF", 17), "Amazon": ("Demand_vF", 18), "Snapdeal": ("Demand_vF", 23), "Others": ("Demand_vF", 209),
    "Ekart_Revised": ("Supply_vF_New", 5), "ATS": ("Supply_vF_New", 6), "Valmo": ("Supply_vF_New", 7),
    "Shadowfax": ("Supply_vF_New", 11), "E-logistics Others": ("Supply_vF_New", 12), "Bluedart": ("Supply_vF_New", 13),
}
MASTER_TOTAL_ROW = {"ATS": 20, "Meesho": 2, "Ajio": 2, "Nykaa Group": 2, "Flipkart": 2, "Myntra": 2, "Amazon": 2, "Snapdeal": 2, "Others": 2}


def col_letter(n):
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


BUSY = (-2146777998, -2147418111, -2147417846)  # Excel busy / call rejected / retry later


def retry(fn, tries=60):
    """Run one Excel call, waiting while Excel reports it is busy."""
    import time
    for i in range(tries):
        try:
            return fn()
        except Exception as e:  # pywintypes.com_error
            codes = [a for a in getattr(e, "args", ()) if isinstance(a, int)]
            inner = e.args[2][5] if len(getattr(e, "args", ())) > 2 and isinstance(e.args[2], tuple) and len(e.args[2]) > 5 else None
            if any(c in BUSY for c in codes + [inner]) and i < tries - 1:
                time.sleep(0.5)
                continue
            raise


def put(rng, prop, value):
    retry(lambda: setattr(rng, prop, value))


def C(ws, r, c):
    """Cell by A1 address (works with late and early COM binding alike)."""
    return ws.Range(f"{col_letter(c)}{r}")


def text(v):
    return "" if v is None else str(v).strip()


def norm(lbl):
    if hasattr(lbl, "strftime"):
        return lbl.strftime("%b'%y").lower()
    return text(lbl).replace("’", "'").replace("June", "Jun").replace("July", "Jul").replace("Sept", "Sep").lower()


def copy_col(ws, r1, r2, c_src, c_dst):
    """Copy formulas/values one column to the right (relative refs shift like Excel's fill-right).
    Works with filtered sheets and skips merged cells."""
    a, b = col_letter(c_src), col_letter(c_dst)
    for r in range(r1, r2 + 1):
        src = ws.Range(f"{a}{r}")
        dst = ws.Range(f"{b}{r}")
        try:
            if src.MergeCells or dst.MergeCells:
                continue
            f = src.Formula2R1C1
            if f in (None, ""):
                continue
            put(dst, "Formula2R1C1", f)
            put(dst, "NumberFormat", src.NumberFormat)
        except Exception as e:
            FAILED.append(f"{ws.Name}!{b}{r}: {str(e)[:120]}")


XL_PASTE_FORMATS = -4122
XL_PASTE_WIDTHS = 8
MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
NOTES = []


def col_index(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def month_label(month, offset=0):
    """'2026-11', -1 → "Oct'26"."""
    y, m = int(month[:4]), int(month[5:7])
    k = y * 12 + (m - 1) + offset
    return f"{MON[k % 12]}'{str(k // 12)[2:]}"


def used_size(ws):
    """Real last row / column (UsedRange can run to row 1,048,576)."""
    try:
        r = ws.Cells.Find("*", ws.Range("A1"), -4123, 2, 1, 2).Row  # xlFormulas, xlPart, xlByRows, xlPrevious
        c = ws.Cells.Find("*", ws.Range("A1"), -4123, 2, 2, 2).Column  # xlByColumns
        return r, c
    except Exception:
        return 0, 0


def copy_format(ws, src_col, dst_col, r1, r2):
    """Borders, fills, fonts, number formats and width of one column onto another (like Format Painter)."""
    a, b = col_letter(src_col), col_letter(dst_col)
    try:
        keep = ws.Range(f"{b}{r1}:{b}{r2}").Formula2
        retry(lambda: ws.Range(f"{a}{r1}:{a}{r2}").Copy(ws.Range(f"{b}{r1}:{b}{r2}")))  # direct copy: no clipboard
        put(ws.Range(f"{b}{r1}:{b}{r2}"), "Formula2", keep)
    except Exception as e:
        NOTES.append(f"{ws.Name}: formats {a}→{b} not copied ({str(e)[:80]})")
    try:
        put(ws.Columns(dst_col), "ColumnWidth", ws.Columns(src_col).ColumnWidth)
    except Exception:
        pass


GROWTH = __import__("re").compile(r"^=(?:IFERROR\()?\(?\$?([A-Z]{1,3})\$?(\d+)\s*/\s*\$?([A-Z]{1,3})\$?(\d+)\s*-\s*1\b")
MONTHISH = __import__("re").compile(r"^(Jan|Feb|Mar|Apr|May|Jun|June|Jul|July|Aug|Sep|Sept|Oct|Nov|Dec)['’]\d{2}$", __import__("re").I)


def growth_runs(ws, new_col, max_r, max_c):
    """MoM / YoY blocks right of the month columns: [(start, end, last_numerator_col, lag)]."""
    from collections import Counter
    if max_r < 1 or max_c <= new_col:
        return []
    grid = ws.Range(f"A1:{col_letter(max_c)}{max_r}").Formula
    info = {}
    for c in range(new_col + 1, max_c + 1):
        cnt = Counter()
        for r in range(max_r):
            f = grid[r][c - 1]
            if not isinstance(f, str) or not f.startswith("="):
                continue
            m = GROWTH.match(f.replace(" ", ""))
            if m and int(m.group(2)) == r + 1 and int(m.group(4)) == r + 1:
                num, den = col_index(m.group(1)), col_index(m.group(3))
                if num - den in (1, 12) and num <= new_col:
                    cnt[(num, num - den)] += 1
        if cnt:
            info[c] = cnt.most_common(1)[0][0]
    runs, cur = [], None
    for c in sorted(info):
        num, lag = info[c]
        if cur and c == cur[1] + 1 and lag == cur[3] and num == cur[2] + 1:
            cur = [cur[0], c, num, lag]
        else:
            if cur:
                runs.append(tuple(cur))
            cur = [c, c, num, lag]
    if cur:
        runs.append(tuple(cur))
    return runs


def extend_growth(ws, new_col, month, header_rows=6, recent=3):
    """Adds the new month to every MoM / YoY block whose latest column is 1–3 months old, the way an analyst
    does it: insert a column after the block, fill right (formats too), fix the month label."""
    added = []
    for _ in range(40):
        max_r, max_c = used_size(ws)
        todo = [r for r in growth_runs(ws, new_col, max_r, max_c) if new_col - recent <= r[2] < new_col]
        if not todo:
            break
        s0, e, num, lag = todo[0]
        width, hidden_last = ws.Columns(e).ColumnWidth, ws.Columns(e).Hidden
        # insert AFTER the block's last column, so nothing that points at the existing columns moves
        retry(lambda: ws.Columns(e + 1).Insert())
        rng_e, rng_n = ws.Range(f"{col_letter(e)}1:{col_letter(e)}{max_r}"), ws.Range(f"{col_letter(e + 1)}1:{col_letter(e + 1)}{max_r}")
        try:
            put(rng_n, "Formula2R1C1", rng_e.Formula2R1C1)  # fill right: one month later
        except Exception:  # merged cells somewhere in the column: go cell by cell
            for r in range(1, max_r + 1):
                a, b = ws.Range(f"{col_letter(e)}{r}"), ws.Range(f"{col_letter(e + 1)}{r}")
                try:
                    if a.MergeCells or b.MergeCells:
                        continue
                    put(b, "Formula2R1C1", a.Formula2R1C1)
                except Exception as ex:
                    FAILED.append(f"{ws.Name}!{col_letter(e + 1)}{r}: {str(ex)[:80]}")
        copy_format(ws, e, e + 1, 1, max_r)
        put(ws.Columns(e + 1), "ColumnWidth", width)
        put(ws.Columns(e + 1), "Hidden", False)
        new_lab = month_label(month, num + 1 - new_col)
        for r in range(1, header_rows + 1):
            v = ws.Range(f"{col_letter(e + 1)}{r}").Formula2
            if isinstance(v, str) and MONTHISH.match(v.strip()):
                put(ws.Range(f"{col_letter(e + 1)}{r}"), "Value2", new_lab)
        added.append(f"{'MoM' if lag == 1 else 'YoY'} {new_lab} at {col_letter(e + 1)}")
    return added


SXD_ROWS = ["Meesho", "Ajio", "Nykaa Group", "Flipkart", "Shopsy", "Myntra", "Amazon", "Others - ecom, D2C"]
SXD_KEYS = ["del", "xb", "sfx", "bd", "valmo", "ekart", "ats", "oth"]  # columns C..J of a v2 block
REF = __import__("re").compile(r"((?:'(?:[^']|'')+'|[A-Za-z_][\w\.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])")


def shift_refs(f, local_by, sheet_by, row_by=0):
    """Moves cell references in a formula: same-sheet refs by local_by columns (also $-fixed ones, because
    each month block is self-contained), refs to other sheets by sheet_by columns (the next month)."""
    if not isinstance(f, str) or not f.startswith("="):
        return f
    out, i = [], 0
    for m in REF.finditer(f):
        pre = f[: m.start()]
        if pre.count('"') % 2:  # inside a text literal
            continue
        sheet, d1, col, d2, row = m.groups()
        by = sheet_by if sheet else local_by
        rr = int(row) + (0 if sheet else row_by)
        out.append(f[i: m.start()] + (sheet or "") + d1 + col_letter(col_index(col) + by) + d2 + str(rr))
        i = m.end()
    out.append(f[i:])
    return "".join(out)


def copy_block(ws, src_c1, n_cols, r1, r2, dst_c1, sheet_by, prev, lab, dst_r1=None):
    """Copies a month block to new columns (and rows): formats, widths, formulas with shifted references, labels renamed."""
    dr = 0 if dst_r1 is None else dst_r1 - r1
    a1 = f"{col_letter(src_c1)}{r1}:{col_letter(src_c1 + n_cols - 1)}{r2}"
    b1 = f"{col_letter(dst_c1)}{r1 + dr}:{col_letter(dst_c1 + n_cols - 1)}{r2 + dr}"
    try:
        retry(lambda: ws.Range(a1).Copy(ws.Range(b1)))  # direct copy (formats); contents are rewritten below
        for k in range(n_cols):
            put(ws.Columns(dst_c1 + k), "ColumnWidth", ws.Columns(src_c1 + k).ColumnWidth)
    except Exception as e:
        NOTES.append(f"{ws.Name}: block formats not copied ({str(e)[:80]})")
    grid = ws.Range(a1).Formula2
    new = []
    for row in grid:
        nr = []
        for v in row:
            if isinstance(v, str) and v.startswith("="):
                nr.append(shift_refs(v, dst_c1 - src_c1, sheet_by, dr))
            elif isinstance(v, str):
                nr.append(v.replace(prev, lab))
            else:
                nr.append("" if v is None else v)
        new.append(tuple(nr))
    put(ws.Range(b1), "Formula2", tuple(new))


def add_supply_x_demand(xl, dm, spec, log):
    """Supply x Demand (v2) tab with every month the portal holds, plus the new month; and a new-month copy of
    the SupplyXDemand_VF carrier-split tables, linked to it."""
    prev, lab, sx = spec["prevLabel"], spec["label"], spec.get("sxd")
    names = [s.Name for s in dm.Sheets]
    if "SupplyXDemand_v2" not in names:
        srcp = spec.get("sxdV2File")
        if not srcp or not os.path.exists(srcp):
            log.append("Supply x Demand: v2 history file not found — tab not added")
            return
        src = xl.Workbooks.Open(os.path.abspath(srcp), 0, True)
        try:
            sw = src.Worksheets("SupplyXDemand_v2")
            r2, c2 = used_size(sw)
            nw = dm.Worksheets.Add(None, dm.Worksheets("SupplyXDemand_VF"))
            nw.Name = "SupplyXDemand_v2"
            addr = f"A1:{col_letter(c2)}{r2}"
            retry(lambda: sw.Range(addr).Copy(nw.Range("A1")))  # direct copy (formats); formulas rewritten below
            for k in range(1, c2 + 1):
                put(nw.Columns(k), "ColumnWidth", sw.Columns(k).ColumnWidth)
            put(nw.Range(addr), "Formula2", sw.Range(addr).Formula2)  # same sheet names here: refs stay internal
            try:
                nw.Activate()
                xl.ActiveWindow.DisplayGridlines = False
            except Exception:
                pass
        finally:
            src.Close(False)
        log.append(f"Supply x Demand: SupplyXDemand_v2 tab added ({os.path.basename(srcp)}, Nov'25 onwards)")
    sw = dm.Worksheets("SupplyXDemand_v2")
    r2, c2 = used_size(sw)
    labels = {i + 1: text(v) for i, v in enumerate(sw.Range(f"A9:{col_letter(c2 + 12)}9").Value[0])}
    starts = [c for c, v in labels.items() if MONTHISH.match(v)]
    if any(norm(labels[c]) == norm(lab) for c in starts):
        log.append(f"Supply x Demand: {lab} block already there — left as is")
        return
    last = max(c for c in starts if norm(labels[c]) == norm(prev)) if any(norm(labels[c]) == norm(prev) for c in starts) else None
    if last is None:
        log.append(f"Supply x Demand: no {prev} block to extend")
        return
    if not sx:
        log.append(f"Supply x Demand: {lab} not added — upload the {lab} Delhivery raw file (with account names) and the Xpressbees files, then run again")
        return
    nb = last + 12
    copy_block(sw, last, 11, 1, r2, nb, 1, prev, lab)
    B = col_letter(nb + 1)  # Total column (the block's first column holds the labels)
    L = lambda k: col_letter(nb + 2 + SXD_KEYS.index(k))  # carrier column
    dem = sx["demand"]
    for i in range(8):
        r = 23 + i
        if sx["amt"]["del"][i] is not None:
            put(sw.Range(f"{L('del')}{r}"), "Formula", f"={sx['amt']['del'][i]:.6f}/{B}{r}")
        put(sw.Range(f"{L('xb')}{r}"), "Formula", f"={sx['amt']['xb'][i]:.6f}/{B}{r}")
        for k in ("sfx", "bd"):
            put(sw.Range(f"{L(k)}{r}"), "Value2", (sx["amt"][k][i] / dem[i]) if dem[i] else 0)
        ek_tot = sum(sx["amt"]["ekart"]) or 1
        f_ek = sw.Range(f"{L('ekart')}{r}").Formula
        if isinstance(f_ek, str) and "*" in f_ek:  # Flipkart / Shopsy / Myntra: Ekart total × this month's split
            put(sw.Range(f"{L('ekart')}{r}"), "Formula", f"={L('ekart')}22*{sx['amt']['ekart'][i] / ek_tot:.7f}/{B}{r}")
    put(sw.Range(f"{L('xb')}10"), "Value2", round(sum(sx["amt"]["xb"]), 6))
    put(sw.Range(f"{col_letter(nb)}8"), "Value2", f"Delhivery / XpressBees: Expert {lab} (Marketplace + B2C); Shadowfax / BlueDart fitted by the portal; captives tied to the Data Model.")
    log.append(f"Supply x Demand: {lab} block at {col_letter(nb)}9 (SupplyXDemand_v2)")

    vf_tables(dm, sw, prev, lab, log)


VF_HIST_ROW = 80  # timeline band below the Oct'26 table: one table per month, Nov'25 onwards


def vf_table(vf, tpl_c, dst_c, dst_r1, tpl_lab, lab, v2c):
    """One carrier-split table pair (Mn + % of platform) in the SupplyXDemand_VF layout, every number linked to the
    month's SupplyXDemand_v2 block (v2c = that block's first column)."""
    copy_block(vf, tpl_c, 9, 46, 70, dst_c, 0, tpl_lab, lab, dst_r1=dst_r1)
    R = lambda rel: dst_r1 + rel  # template row 46 → rel 0
    C = lambda k: col_letter(dst_c + k)
    V = lambda k, r: f"SupplyXDemand_v2!{col_letter(v2c + k)}{r}"  # k: 1 Total, 2 del, 3 xb, 4 sfx, 5 bd, 6 valmo, 7 ekart, 8 ats
    put(vf.Range(f"{C(0)}{R(2)}"), "Value2", lab)
    put(vf.Range(f"{C(0)}{R(14)}"), "Value2", lab)
    put(vf.Range(f"{C(1)}{R(3)}"), "Formula", f"={V(1, 10)}")
    for i in range(8):
        r = R(16 + i)
        put(vf.Range(f"{C(1)}{r}"), "Formula", f"={V(1, 23 + i)}")
        for k in range(4):
            put(vf.Range(f"{C(2 + k)}{r}"), "Formula", f"={V(2 + k, 23 + i)}")
        put(vf.Range(f"{C(6)}{r}"), "Formula", f"={V(6, 23 + i)}+{V(7, 23 + i)}+{V(8, 23 + i)}")
    for k in range(5):
        put(vf.Range(f"{C(2 + k)}{R(3)}"), "Formula", f"=SUM({C(2 + k)}{R(4)}:{C(2 + k)}{R(11)})")


def vf_tables(dm, sw, prev, lab, log):
    """SupplyXDemand_VF: the new month next to the previous month's table (row 48), plus a timeline of every month
    the SupplyXDemand_v2 tab holds (row 80 onwards), all in the Oct'26 table's layout."""
    vf = dm.Worksheets("SupplyXDemand_VF")
    r2, c2 = used_size(sw)
    v2 = {}
    for i, v in enumerate(sw.Range(f"A9:{col_letter(c2 + 12)}9").Value[0]):
        if MONTHISH.match(text(v)):
            v2[norm(text(v))] = (i + 1, text(v))
    tpl = None
    for c in range(1, 300):
        if norm(vf.Range(f"{col_letter(c)}48").Value) == "oct'26" and text(vf.Range(f"{col_letter(c + 1)}48").Value) == "Total":
            tpl = c
            break
    if tpl is None:
        log.append("SupplyXDemand_VF: Oct'26 table (row 48) not found — month tables not added")
        return
    made = []
    # latest-month table beside the previous month's (row 48)
    row48 = {norm(vf.Range(f"{col_letter(c)}48").Value): c for c in range(tpl, tpl + 300, 10)}
    if norm(lab) not in row48 and norm(prev) in row48 and norm(lab) in v2:
        dst = row48[norm(prev)] + 10
        if not any(text(v) for row in vf.Range(f"{col_letter(dst)}46:{col_letter(dst + 8)}70").Value for row in [row] for v in row):
            vf_table(vf, tpl, dst, 46, "Oct'26", lab, v2[norm(lab)][0])
            made.append(f"{lab} at {col_letter(dst)}48")
    # timeline: every v2 month, in order
    put(vf.Range(f"{col_letter(tpl)}{VF_HIST_ROW - 1}"), "Value2", "Supply x Demand by month (shipments in Mn and % of each platform) — linked to the SupplyXDemand_v2 tab")
    vf.Range(f"{col_letter(tpl)}{VF_HIST_ROW - 1}").Font.Bold = True
    for i, key in enumerate(sorted(v2, key=lambda k: v2[k][0])):
        dst = tpl + 10 * i
        cur = norm(vf.Range(f"{col_letter(dst)}{VF_HIST_ROW + 2}").Value)
        if cur == key:
            continue
        vf_table(vf, tpl, dst, VF_HIST_ROW, "Oct'26", v2[key][1], v2[key][0])
        made.append(f"{v2[key][1]} at {col_letter(dst)}{VF_HIST_ROW + 2}")
    log.append("SupplyXDemand_VF: " + (", ".join(made) if made else "month tables already there"))


STAGE = ['start']
FAILED = []


def main(spec_path):
    spec = json.load(open(spec_path, encoding="utf-8"))
    prev, lab = spec["prevLabel"], spec["label"]  # e.g. Oct'26, Nov'26
    os.makedirs(spec["outDir"], exist_ok=True)
    demand_out = os.path.join(spec["outDir"], spec["demandOutName"])
    dm_out = os.path.join(spec["outDir"], spec["dmOutName"])
    master_out = os.path.join(spec["outDir"], spec["masterOutName"]) if spec.get("masterIn") else None
    shutil.copyfile(spec["demandBase"], demand_out)
    shutil.copyfile(spec["dmBase"], dm_out)
    if master_out:
        shutil.copyfile(spec["masterIn"], master_out)

    log, checks = [], {}
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    try:
        xl = win32.gencache.EnsureDispatch(xl)  # early binding: Cells(r, c), Formula2… behave the same in every environment
    except Exception:
        pass
    own_pid = None
    try:
        import win32process
        own_pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]  # only this hidden instance
    except Exception:
        pass
    try:
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.AskToUpdateLinks = False
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        inp = xl.Workbooks.Open(os.path.abspath(spec["inputFile"]), 0, True)  # UpdateLinks=0, ReadOnly
        dem = xl.Workbooks.Open(os.path.abspath(demand_out), 0)
        dm = xl.Workbooks.Open(os.path.abspath(dm_out), 0)
        xl.Calculation = XL_CALC_MANUAL

        # 1. Point the Data Model's link to the Demand file at the new month's copy (both open,
        #    so column inserts below move the Data Model's external references too).
        for src in (dm.LinkSources(1) or []):
            if os.path.basename(str(src)).lower().replace("%20", " ") == "logistics demand_fy26.xlsx":
                dm.ChangeLink(src, os.path.abspath(demand_out), 1)
                log.append(f"Data Model link → {os.path.basename(demand_out)} (was {src})")

        # 2. Demand_Data: find the previous-month column of every block from the row-7 labels.
        dd = dem.Worksheets("Demand_Data")
        row7 = dd.Range("A7:ZZ7").Value[0]
        prev_cols = [i + 1 for i, v in enumerate(row7) if norm(v).endswith(norm(prev)) and i + 1 >= 7]
        # keep the first occurrence per block (stop before stale 2024-only blocks)
        prev_cols = sorted(prev_cols)[: len(BLOCKS)]
        if len(prev_cols) != len(BLOCKS):
            raise RuntimeError(f"Demand_Data: found {len(prev_cols)} '{prev}' columns, expected {len(BLOCKS)}: {[col_letter(c) for c in prev_cols]}")
        for c in prev_cols:
            if norm(row7[c]).endswith(norm(prev)):  # column right after must not already be the new month
                raise RuntimeError(f"Demand_Data column {col_letter(c + 1)} already holds '{row7[c]}'")
        for c in sorted(prev_cols, reverse=True):
            STAGE[0] = f'Demand_Data insert after {col_letter(c)}'
            retry(lambda: dd.Range(f"{col_letter(c + 1)}:{col_letter(c + 1)}").EntireColumn.Insert())
        new_prev = [c + i for i, c in enumerate(prev_cols)]  # each block shifted by the inserts to its left
        block_col = {}
        for name, c in zip(BLOCKS, new_prev):
            STAGE[0] = f'Demand_Data copy {name} {col_letter(c)}'
            copy_col(dd, 5, 226, c, c + 1)
            hdr = C(dd, 7, c + 1)
            put(hdr, "Value2", text(C(dd, 7, c).Value).replace(prev, lab).replace(prev.replace("'", "’"), lab))
            block_col[name] = c + 1
        log.append("Demand_Data: " + ", ".join(f"{k} {col_letter(v)}" for k, v in block_col.items()))

        # input blocks: XLOOKUP rows → the new input file; Flipkart / Amazon typed
        in_name = os.path.basename(spec["inputFile"]).replace("'", "''")
        in_sheet = spec["inputSheet"].replace("'", "''")
        # quoted external reference, allowing doubled apostrophes inside (folder "Oct''26", sheet "All players- Oct''26")
        ext = re.compile(r"'(?:[^']|'')*\[(?:[^']|'')*'!")
        relinked = 0
        for name, field in INPUT_BLOCK_FIELDS.items():
            c = block_col[name]
            prev_l, new_l = col_letter(c - 1), col_letter(c)
            for r in range(8, 216):
                src = dd.Range(f"{prev_l}{r}")
                f = src.Formula2 if src.HasFormula else ""
                if "XLOOKUP" in f.upper():
                    # same lookup as the previous month (key stays column B), new input file
                    put(dd.Range(f"{new_l}{r}"), "Formula2", ext.sub(f"'[{in_name}]{in_sheet}'!", f))
                    relinked += 1
            for r, key in ((8, "flipkart"), (9, "amazon")):
                v = (spec.get(key) or {}).get(field)
                if v is not None:
                    put(dd.Range(f"{new_l}{r}"), "Value2", v)
        log.append(f"Demand_Data: {relinked} input lookups now read '{spec['inputSheet']}' of {os.path.basename(spec['inputFile'])}")

        # SGMV = GGMV × (1 − cancellation) of the SAME month (the Jul–Oct'26 columns point at RVP Jan–Apr'24).
        sg, gg, ca = block_col["SGMV"], col_letter(block_col["GGMV"]), col_letter(block_col["Cancellations"])
        fixed = 0
        for r in list(range(8, 216)) + [220]:
            cell = C(dd, r, sg)
            if cell.HasFormula and re.match(r"^=IFERROR\(\(\w+\d+\*\(1-\w+\d+\)\),\"\"\)$", cell.Formula.replace(" ", "")):
                put(cell, "Formula", f'=IFERROR(({gg}{r}*(1-{ca}{r})),"")')
                fixed += 1
        log.append(f"Demand_Data: SGMV {lab} uses {lab} cancellations ({fixed} rows)")

        # 3. Shipment Number: new column after the previous month
        sn = dem.Worksheets("Shipment Number")
        row2 = sn.Range("A2:BZ2").Value[0]
        pc = next(i + 1 for i, v in enumerate(row2) if norm(v) == norm(prev) or (hasattr(v, "strftime") and v.strftime("%b'%y").lower() == norm(prev)))
        STAGE[0] = 'Shipment Number'
        retry(lambda: sn.Range(f"{col_letter(pc + 1)}:{col_letter(pc + 1)}").EntireColumn.Insert())
        copy_col(sn, 2, 5, pc, pc + 1)
        put(C(sn, 2, pc + 1), "Value2", lab)
        put(C(sn, 3, pc + 1), "Value2", spec["actual"])
        copy_format(sn, pc, pc + 1, 1, 12)
        g = extend_growth(sn, pc + 1, spec["month"], header_rows=2)
        log.append(f"Shipment Number: {lab} in {col_letter(pc + 1)} (Actual {spec['actual']:.3f})" + (f"; growth: {', '.join(g)}" if g else ""))

        # 4. Data Model › Demand_Shipped U 141025
        ds = dm.Worksheets("Demand_Shipped U 141025")
        dc = next(i + 1 for i, v in enumerate(ds.Range("A4:GZ4").Value[0]) if norm(v) == norm(prev))
        STAGE[0] = 'Demand_Shipped'
        retry(lambda: ds.Range(f"{col_letter(dc + 1)}:{col_letter(dc + 1)}").EntireColumn.Insert())
        copy_col(ds, 1, 271, dc, dc + 1)
        n = dc + 1
        put(C(ds, 4, n), "Value2", lab)
        for k, r in NAMED_ROWS.items():
            put(C(ds, r, n), "Value2", spec["named"][k])
        for k, r in SUPPLY_ROWS.items():
            put(C(ds, r, n), "Value2", spec["supply"][k])
        for k, r in CAPTIVE_ROWS.items():
            put(C(ds, r, n), "Value2", spec["captive"][k])
        copy_format(ds, dc, n, 1, 271)
        g = extend_growth(ds, n, spec["month"], header_rows=4)
        log.append(f"Demand_Shipped U 141025: {lab} in {col_letter(n)}" + (f"; growth: {', '.join(g)}" if g else ""))

        # 5. Demand_vF and Supply_vF_New: free column after the previous month
        dv = dm.Worksheets("Demand_vF")
        dv.Calculate()
        dvc = next(i + 1 for i, v in enumerate(dv.Range("A4:GZ4").Value[0]) if norm(v) == norm(prev))
        if text(C(dv, 6, dvc + 1).Formula):
            raise RuntimeError(f"Demand_vF column {col_letter(dvc + 1)} is not empty")
        copy_col(dv, 4, 254, dvc, dvc + 1)
        sv = dm.Worksheets("Supply_vF_New")
        sv.Calculate()
        svc = next(i + 1 for i, v in enumerate(sv.Range("A3:GZ3").Value[0]) if norm(v) == norm(prev))
        if text(C(sv, 5, svc + 1).Formula):
            raise RuntimeError(f"Supply_vF_New column {col_letter(svc + 1)} is not empty")
        copy_col(sv, 2, 14, svc, svc + 1)
        put(C(sv, 12, svc + 1), "Value2", spec["elogOthers"])
        copy_format(dv, dvc, dvc + 1, 1, 254)
        copy_format(sv, svc, svc + 1, 1, 40)
        g1 = extend_growth(dv, dvc + 1, spec["month"], header_rows=4)
        g2 = extend_growth(sv, svc + 1, spec["month"], header_rows=3)
        log.append(f"Demand_vF {col_letter(dvc + 1)}, Supply_vF_New {col_letter(svc + 1)}" + (f"; growth: {', '.join(g1 + g2)}" if g1 or g2 else ""))
        STAGE[0] = 'Supply x Demand'
        add_supply_x_demand(xl, dm, spec, log)

        # 6. Recalculate and read back the chain
        xl.Calculation = XL_CALC_AUTO
        retry(lambda: xl.CalculateFull())
        tc = block_col["Total"]
        checks = {
            "demandFileBottomUp": C(dd, 5, tc).Value,
            "shipmentNumberActual": C(sn, 3, pc + 1).Value,
            "shipmentNumberOtherTeams": C(sn, 4, pc + 1).Value,
            "dmDemandTotal": C(ds, 172, n).Value,
            "dmOthers": C(ds, 168, n).Value,
            "dmSupplyTotal": C(ds, 247, n).Value,
            "dmDeviation": C(ds, 251, n).Value,
            "demandVfTotal": C(dv, 5, dvc + 1).Value,
            "supplyVfTotal": C(sv, 4, svc + 1).Value,
            "supplyVf": {C(sv, r, 2).Value.strip(): C(sv, r, svc + 1).Value for r in range(5, 14) if C(sv, r, 2).Value},
            "shopsy": C(dv, 16, dvc + 1).Value,
            "shopsyFormula": C(dv, 16, dvc + 1).Formula,
            "dmTotalFormula": C(ds, 172, n).Formula,
        }
        dem.Save()
        dm.Save()

        # 7. Master: player totals become links to the new Data Model column
        if master_out:
            ms = xl.Workbooks.Open(os.path.abspath(master_out), 0)
            dm_name = os.path.basename(dm_out).replace("'", "''")
            linked = []
            for tab, (sheet, row) in MASTER_LINKS.items():
                ws = ms.Worksheets(tab)
                hdr = ws.Range("A1:GZ1").Value[0]
                cols = [i + 1 for i, v in enumerate(hdr) if norm(v) == norm(lab)]
                if not cols:
                    raise RuntimeError(f"Master tab {tab} has no {lab} column")
                tr = MASTER_TOTAL_ROW.get(tab, 22)
                dmcol = col_letter(dvc + 1 if sheet == "Demand_vF" else svc + 1)
                put(C(ws, tr, cols[0]), "Formula", f"='[{dm_name}]{sheet}'!{dmcol}{row}")
                linked.append(f"{tab} {col_letter(cols[0])}{tr} → {sheet}!{dmcol}{row} = {C(ws, tr, cols[0]).Value:.3f}")
            grown = []
            for ws in ms.Worksheets:
                try:
                    hdr = ws.Range("A1:GZ1").Value[0]
                except Exception:
                    continue
                nc = [i + 1 for i, v in enumerate(hdr) if norm(v) == norm(lab)]
                oc = [i + 1 for i, v in enumerate(hdr) if norm(v) == norm(prev)]
                if not nc or not oc or oc[0] != nc[0] - 1:
                    continue
                STAGE[0] = f"Master {ws.Name} format/growth"
                r_last, _ = used_size(ws)
                copy_format(ws, oc[0], nc[0], 1, max(r_last, 2))
                g = extend_growth(ws, nc[0], spec["month"], header_rows=3)
                if g:
                    grown.append(f"{ws.Name}: {', '.join(g)}")
            log.append("Master MoM / YoY: " + ("; ".join(grown) if grown else "nothing to add"))
            retry(lambda: xl.CalculateFull())
            ms.Save()
            ms.Close(False)
            log.append("Master links: " + "; ".join(linked))
        dm.Close(False)
        dem.Close(False)
        inp.Close(False)
    finally:
        try:
            for wb in list(xl.Workbooks):
                wb.Close(False)
        except Exception:
            pass
        try:
            xl.Quit()
        except Exception:
            pass
        del xl
        pythoncom.CoUninitialize()
        if own_pid:
            import subprocess, time
            time.sleep(1.5)
            subprocess.run(["taskkill", "/PID", str(own_pid), "/F"], capture_output=True)  # our instance only, if still alive
    log.extend(NOTES[:20])
    out = {"ok": True, "failedCells": FAILED[:20], "demand": demand_out, "dm": dm_out, "master": master_out, "log": log, "checks": checks}
    print(json.dumps(out, default=str))


if __name__ == "__main__":
    try:
        main(sys.argv[1])
    except Exception as e:  # report cleanly to the portal
        import traceback
        tb = traceback.extract_tb(e.__traceback__)
        where = next((f"line {t.lineno}: {t.line}" for t in reversed(tb) if t.filename.endswith("build_month_workbooks.py")), "")
        print(json.dumps({"ok": False, "error": f"[{STAGE[0]}] {type(e).__name__}: {e} ({where})"}))
        sys.exit(1)
