"""Add XpressBees client-level Expert data (FW, RVP; RTO not reported) next to the Delhivery top-75
in Delhivery_Top75_Clients_Jul'26-Sep26_Updated.xlsx, via XLOOKUP into a formula-driven XB summary."""
import re, shutil, copy
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # project root (05_Scripts/python -> root)
os.chdir(ROOT)

BOOK = "03_Outputs/Top 75 Clients/Delhivery_Top75_Clients_Jul'26-Sep26_Updated.xlsx"
XB = "01_Inputs/XpressBees/XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx"
LAKH = 100000
MONTHS = [("Jul'26", "July"), ("Aug'26", "August"), ("Sep'26", "September")]
NAVY, WHITE, BLUE, GREEN, YEL, XBFILL = "17324D", "FFFFFF", "EAF1F7", "E2F0D9", "FFF2CC", "FDE9D9"
fill = lambda c: PatternFill("solid", fgColor=c)

# XB raw client -> top-75 client name (Delhivery naming). Patterns run on lower-case alphanumerics.
TARGETS = [
    ("Meesho (FTPL)", [r"^ftpl", r"^meesho"]), ("Superstore By Nykaa", [r"superstorebynykaa"]), ("Nykaa", [r"^nykaa"]),
    ("Flipkart", [r"^flipkart"]), ("Amazon", [r"^amazon"]), ("Ajio", [r"^ajio"]), ("KartRocket", [r"^kartrocket"]),
    ("Shiprocket", [r"^shiprocket", r"^shiproket"]), ("Snapdeal", [r"^snapdeal"]), ("Nushop", [r"^nushop"]),
    ("Nimbus", [r"^nimbus"]), ("JioMart", [r"^jiomart"]), ("Myntra", [r"^myntra"]), ("H&M", [r"^hmhennes", r"^handm$"]),
    ("Mamaearth", [r"^mamaearth", r"^honasa"]), ("FedEx", [r"^fedex"]), ("Herbalife", [r"^herbalife"]),
    ("Purplle", [r"^purplle"]), ("FirstCry", [r"^firstcry"]), ("Shein", [r"^shein"]), ("Naaptol", [r"^naaptol"]),
    ("Tensor", [r"^tensorlogistics"]), ("Prozo", [r"^prozo"]), ("Zara", [r"^zara$"]), ("Lenskart", [r"^lenskart"]),
    ("Shipfast", [r"^shipfast"]), ("mCaffeine", [r"^mcaffeine"]), ("iThink Logistics", [r"^ithink"]),
    ("Hyphen", [r"^hyphen"]), ("Tata 1mg", [r"^www1mgcom", r"^1mg", r"^tata1mg"]), ("Shipway", [r"^shipway"]),
    ("Mosaic Wellness", [r"^mosaic"]), ("Traya", [r"^traya"]), ("Discover Pilgrim", [r"^pilgrim", r"^discoverpilgrim"]),
    ("Paytm", [r"^paytm"]), ("PhonePe", [r"^phonepe"]), ("Fynd", [r"^fynd"]), ("Sanyasi", [r"^sanyasi"]),
    ("HealthKart", [r"^healthkart"]), ("Bombay Shaving Co", [r"^bombayshaving"]), ("The Souled Store", [r"souledstore"]),
    ("Hopscotch", [r"^hopscotch"]), ("Velocity", [r"^velocity"]), ("GoEx", [r"^goex"]), ("RapidShyp", [r"^rapidshyp"]),
    ("Shipmozo", [r"^shipmozo"]), ("Selloship", [r"^selloship"]), ("Wareiq", [r"^wareiq"]),
    ("Physics Wallah", [r"^physicswallah"]), ("Apollo", [r"^apollo"]), ("Tira Beauty", [r"^tirabeauty"]),
    ("Smytten", [r"^smytten"]), ("Newme", [r"^newme"]), ("CRED", [r"^cred"]), ("SBI Card", [r"^sbicard"]),
    ("Axis Bank", [r"^axisbank"]), ("boAt", [r"^boat", r"^imaginemarketing"]), ("EF Logistics", [r"^eflogistics"]),
    ("Exyte", [r"^exyte"]), ("Idam", [r"^idam"]), ("Ketch", [r"^ketch"]), ("Dotkey", [r"^dotkey"]),
    ("Gharsoaps", [r"^gharsoap"]), ("Dslr", [r"^dslr"]), ("Fixfeels", [r"^fixfeels"]), ("Fnp", [r"^fnp", r"^fernsnpetals"]),
    ("Incnut", [r"^incnut"]), ("Jiffyworld500Surface", [r"^jiffyworld"]), ("Poptech", [r"^poptech"]),
    ("RashanBox", [r"^rashanbox"]), ("SRMSP", [r"^srmsp"]), ("Savana", [r"^savana"]), ("Scalemint", [r"^scalemint"]),
    ("Sudathi", [r"^sudathi"]), ("The Jewellery", [r"^thejewellery"]), ("Wayuvega", [r"^wayuvega"]),
    ("Ongrid", [r"^ongrid"]), ("Dfs Plumgoodness", [r"^plumgoodness"]), ("Arvindinternet", [r"^arvindinternet"]),
    ("Newtap", [r"^newtap"]), ("Zerakimarketingllp [seller fb8428]", [r"^zeraki"]), ("Delhivery Direct", [r"^delhiverydirect"]),
    ("Abstract Imp", [r"^abstractimp"]), ("Itl", [r"^itl$"]), ("Cloud", [r"^cloud$"]), ("Swift", [r"^swift$"]),
]
NOT_MAPPED = "(not a Delhivery top-75 client)"


def map_xb(name):
    n = re.sub(r"[^a-z0-9]", "", str(name).lower())
    for target, pats in TARGETS:
        if any(re.search(p, n) for p in pats):
            return target
    return NOT_MAPPED


# ---------- XB Expert data (Master Data: one row per raw XB client, monthly FW / RVP) ----------
md = pd.read_excel(XB, sheet_name="Master Data", header=2)
md = md[md["Client"].notna() & ~md["Client"].astype(str).str.upper().str.startswith("TOTAL")].copy()
rows = []
for m, full in MONTHS:
    fw = pd.to_numeric(md[f"{full} FW"], errors="coerce").fillna(0)
    rvp = pd.to_numeric(md[f"{full} RVP"], errors="coerce").fillna(0)
    for name, f, r in zip(md["Client"], fw, rvp):
        if f or r:
            rows.append((m, str(name).strip(), map_xb(name), f, r))
xb = pd.DataFrame(rows, columns=["Month", "XB Client", "Mapped", "FW", "RVP"])
rollup = pd.read_excel(XB, sheet_name="Client Rollup", header=5)
for m, _ in MONTHS:
    s = xb[xb.Month == m]
    ref = pd.to_numeric(rollup[f"{m} Total"], errors="coerce").sum()
    assert round(s.FW.sum() + s.RVP.sum()) == round(ref), (m, s.FW.sum() + s.RVP.sum(), ref)
    print(m, "XB total", int(s.FW.sum() + s.RVP.sum()), "= Client Rollup", int(ref))

shutil.copyfile(BOOK, BOOK.replace(".xlsx", "_backup_before_XB.xlsx"))
wb = openpyxl.load_workbook(BOOK)
for n in ["XB Raw Client Data", "XB Client Summary"]:
    if n in wb.sheetnames:
        del wb[n]


def title(ws, t, note, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws["A1"] = t; ws["A1"].font = Font(bold=True, size=14, color=WHITE); ws["A1"].fill = fill(NAVY)
    ws["A2"] = note; ws["A2"].font = Font(italic=True); ws["A2"].fill = fill(BLUE)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top"); ws.row_dimensions[2].height = 45


def hdr(ws, row, heads, widths):
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h); c.font = Font(bold=True, color=WHITE); c.fill = fill(NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 38
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[L(j)].width = w


# ---------- Sheet 1: XB raw client rows (source values, lakh) ----------
raw = wb.create_sheet("XB Raw Client Data")
title(raw, "XpressBees Expert Data - Client Level, Jul'26-Sep'26 (Lakh)",
      "Source: XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx, Master Data (daily FW + RVP raw tabs aggregated per client). "
      "XB Expert data reports Forward (FW) and RVP only - RTO is not reported. 'Mapped Client' = matching Delhivery top-75 client name.", 7)
hdr(raw, 4, ["Month", "XB Raw Client", "Mapped Client (Delhivery name)", "XB Forward (Lakh)", "XB RVP (Lakh)", "XB Total (Lakh)", "Lookup Key"],
    [10, 46, 34, 16, 14, 14, 44])
xb = xb.sort_values(["Month", "FW"], ascending=[True, False], key=lambda s: s.map({m: i for i, (m, _) in enumerate(MONTHS)}) if s.name == "Month" else s)
r = 5
for t in xb.itertuples():
    raw.cell(r, 1, t.Month); raw.cell(r, 2, t._2); raw.cell(r, 3, t.Mapped)
    raw.cell(r, 4, t.FW / LAKH).number_format = "#,##0.0000"
    raw.cell(r, 5, t.RVP / LAKH).number_format = "#,##0.0000"
    raw.cell(r, 6, f"=D{r}+E{r}").number_format = "#,##0.0000"
    raw.cell(r, 7, f'=A{r}&"|"&C{r}')
    if t.Mapped == NOT_MAPPED:
        raw.cell(r, 3).font = Font(color="808080")
    r += 1
raw_last = r - 1
raw.freeze_panes = "C5"; raw.auto_filter.ref = f"A4:G{raw_last}"

# ---------- Sheet 2: XB summary per month x client (SUMIFS on raw) ----------
summ = wb.create_sheet("XB Client Summary")
title(summ, "XpressBees - Client Summary by Month (Lakh)",
      "SUMIFS of 'XB Raw Client Data' by Month and Mapped Client. The month sheets XLOOKUP the Lookup Key (Month|Client); "
      "a client with no XB shipments returns NA.", 8)
hdr(summ, 4, ["Lookup Key", "Month", "Client (Delhivery name)", "XB Forward (Lakh)", "XB RVP (Lakh)", "XB Total (Lakh)", "XB RVP %", "XB Raw Accounts Matched"],
    [44, 10, 34, 16, 14, 14, 10, 60])
R = f"'XB Raw Client Data'!$A$5:$A${raw_last}"; C = f"'XB Raw Client Data'!$C$5:$C${raw_last}"
r = 5
summary_rows = {}
for m, _ in MONTHS:
    s = xb[(xb.Month == m) & (xb.Mapped != NOT_MAPPED)]
    for client, g in sorted(s.groupby("Mapped"), key=lambda kv: -(kv[1].FW.sum() + kv[1].RVP.sum())):
        summ.cell(r, 1, f'=B{r}&"|"&C{r}'); summ.cell(r, 2, m); summ.cell(r, 3, client)
        summ.cell(r, 4, f"=SUMIFS('XB Raw Client Data'!$D$5:$D${raw_last},{R},B{r},{C},C{r})").number_format = "#,##0.0000"
        summ.cell(r, 5, f"=SUMIFS('XB Raw Client Data'!$E$5:$E${raw_last},{R},B{r},{C},C{r})").number_format = "#,##0.0000"
        summ.cell(r, 6, f"=D{r}+E{r}").number_format = "#,##0.0000"
        summ.cell(r, 7, f"=IFERROR(E{r}/F{r},0)").number_format = "0.0%"
        summ.cell(r, 8, "; ".join(g.sort_values("FW", ascending=False)["XB Client"]))
        summary_rows[(m, client)] = (g.FW.sum(), g.RVP.sum())
        r += 1
summ_last = r - 1
summ.freeze_panes = "D5"; summ.auto_filter.ref = f"A4:H{summ_last}"

# ---------- Month sheets: correct Delhivery labels + XB columns via XLOOKUP ----------
K = f"'XB Client Summary'!$A$5:$A${summ_last}"
col = lambda c: f"'XB Client Summary'!${c}$5:${c}${summ_last}"
XB_HEADS = ["XB Forward (Lakh)", "XB RTO (Lakh)", "XB RVP (Lakh)", "XB Total Shipments (Lakh)", "XB RVP %", "XB Raw Accounts Matched"]
stats = {}
for m, _ in MONTHS:
    ws = wb[f"{m} Top 75"]
    # Delhivery: E holds DTO (= RVP) and F holds RTO in the source - fix the swapped labels
    ws["E3"] = "RVP / DTO (Lakh)"; ws["F3"] = "RTO (Lakh)"; ws["H3"] = "RVP %"; ws["I3"] = "RTO%"
    for rr in range(4, 82):  # H = E/G, I = F/G already; labels now match the data
        pass
    style = ws["M3"]
    start = 14  # column N
    for j, h in enumerate(XB_HEADS):
        c = ws.cell(3, start + j, h)
        c.font = copy.copy(style.font); c.fill = fill("C0504D"); c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[L(start + j)].width = 14 if j < 5 else 60
    found = 0
    for rr in range(4, 79):
        key = f'"{m}|"&$B{rr}'
        ws.cell(rr, 14, f'=_xlfn.XLOOKUP({key},{K},{col("D")},"NA",0)').number_format = "#,##0.00"
        ws.cell(rr, 15, "NA")
        ws.cell(rr, 16, f'=_xlfn.XLOOKUP({key},{K},{col("E")},"NA",0)').number_format = "#,##0.00"
        ws.cell(rr, 17, f'=_xlfn.XLOOKUP({key},{K},{col("F")},"NA",0)').number_format = "#,##0.00"
        ws.cell(rr, 18, f'=_xlfn.XLOOKUP({key},{K},{col("G")},"NA",0)').number_format = "0.0%"
        ws.cell(rr, 19, f'=_xlfn.XLOOKUP({key},{K},{col("H")},"NA",0)')
        for c in range(14, 20):
            ws.cell(rr, c).fill = fill(XBFILL); ws.cell(rr, c).alignment = Alignment(horizontal="right") if c < 19 else Alignment()
        found += (m, ws.cell(rr, 2).value) in summary_rows
    # totals
    xtot = xb[xb.Month == m]
    ws.cell(79, 14, "=SUM(N4:N78)"); ws.cell(79, 16, "=SUM(P4:P78)"); ws.cell(79, 17, "=SUM(Q4:Q78)"); ws.cell(79, 18, "=IFERROR(P79/Q79,0)")
    ws.cell(80, 14, "=N81-N79"); ws.cell(80, 16, "=P81-P79"); ws.cell(80, 17, "=N80+P80"); ws.cell(80, 18, "=IFERROR(P80/Q80,0)")
    ws.cell(81, 14, xtot.FW.sum() / LAKH); ws.cell(81, 16, xtot.RVP.sum() / LAKH); ws.cell(81, 17, "=N81+P81"); ws.cell(81, 18, "=IFERROR(P81/Q81,0)")
    ws.cell(82, 14, "XB month total = XB Client Rollup (Expert)")
    for rr in (79, 80, 81):
        ws.cell(rr, 15, "NA")
        for c in (14, 16, 17):
            ws.cell(rr, c).number_format = "#,##0.00"; ws.cell(rr, c).font = Font(bold=True)
        ws.cell(rr, 18).number_format = "0.0%"
    stats[m] = (found, xtot.FW.sum() / LAKH, xtot.RVP.sum() / LAKH)

# Read Me note
if "Read Me" in wb.sheetnames:
    rm = wb["Read Me"]
    rr = rm.max_row + 2
    rm.cell(rr, 1, "XpressBees columns").font = Font(bold=True)
    rm.cell(rr, 2, "Columns N-S on each month sheet show the same client's XpressBees Expert data (Forward, RVP, Total, RVP %) via XLOOKUP "
                   "into 'XB Client Summary' (SUMIFS of 'XB Raw Client Data'). NA = the client has no XpressBees shipments that month. "
                   "XB RTO is NA for every client because the XpressBees Expert data does not report RTO. "
                   "Delhivery headers corrected: column E = RVP / DTO, column F = RTO (values unchanged).").alignment = Alignment(wrap_text=True, vertical="top")
    rm.row_dimensions[rr].height = 75

wb.save(BOOK)
print("saved", BOOK)
for m, (found, fw, rvp) in stats.items():
    print(m, f"top-75 clients with XB data: {found}/75; XB month FW {fw:.2f} RVP {rvp:.2f} lakh")
    for (mm, c), (f, v) in sorted(summary_rows.items(), key=lambda kv: -sum(kv[1])):
        if mm == m:
            print("   ", c, round(f / LAKH, 2), round(v / LAKH, 2))
