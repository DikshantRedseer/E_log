import sys, os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # project root (05_Scripts/python -> root)
os.chdir(ROOT)
sys.path.insert(0, os.path.dirname(__file__))
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from top75_combine import combined_client

SRC = "01_Inputs/Delhivery/Delhivery_75.xlsx"; OUT = "03_Outputs/Top 75 Clients/Delhivery_Top75_Clients_Jul-Sep26.xlsx"; LAKH = 100000; TOP = 75
NAVY, WHITE, BLUE, GREEN, YEL = "17324D", "FFFFFF", "EAF1F7", "E2F0D9", "FFF2CC"
fill = lambda c: PatternFill("solid", fgColor=c)
x = pd.ExcelFile(SRC)
months = ["Jul'26", "Aug'26", "Sep'26"]
data = {}
for m in months:
    df = x.parse(m)
    df = df[df["cl"].notna()].copy()
    for c in ["Delivered", "DTO", "RTO", "Total"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    assert (df.Delivered + df.DTO + df.RTO == df.Total).all(), m
    cc = df.apply(lambda r: combined_client(r.cl, r.cl_cat), axis=1)
    df["Client"] = [a for a, _ in cc]
    df["Rule"] = [b for _, b in cc]
    df = df.sort_values("Total", ascending=False)
    g = (df.groupby("Client", sort=False)
           .agg(Delivered=("Delivered", "sum"), DTO=("DTO", "sum"), RTO=("RTO", "sum"), Total=("Total", "sum"),
                Accounts=("cl", "count"), Cats=("cl_cat", lambda s: ", ".join(sorted(set(map(str, s))))),
                Names=("cl", lambda s: "; ".join(s.astype(str))), Rule=("Rule", "first"))
           .sort_values("Total", ascending=False).reset_index())
    g["Rank"] = range(1, len(g) + 1)
    data[m] = (df, g)
    print(m, "rows", len(df), "total", int(df.Total.sum()), "combined clients", len(g),
          "top75 share", round(g.Total[:TOP].sum() / df.Total.sum() * 100, 1))

wb = Workbook()


def hdr(ws, row, heads, widths=None):
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h)
        c.font = Font(bold=True, color=WHITE)
        c.fill = fill(NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 38
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[L(j)].width = w


def title(ws, t, note, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
    ws["A1"] = t
    ws["A1"].font = Font(bold=True, size=14, color=WHITE)
    ws["A1"].fill = fill(NAVY)
    ws["A2"] = note
    ws["A2"].font = Font(italic=True)
    ws["A2"].fill = fill(BLUE)
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 45


# ---- Read Me
ws = wb.active
ws.title = "Read Me"
ws.column_dimensions["A"].width = 24
ws.column_dimensions["B"].width = 120
title(ws, "Delhivery - Top 75 Clients by Month (Jul'26-Sep'26)", "Source: Delhivery_75.xlsx (Delhivery Expert raw client data).", 2)
notes = [
    ("Units", "Shipments in LAKH (1 lakh = 100,000). Shipments = Delivered + DTO + RTO (the source 'Total' column)."),
    ("Combining clients", "The raw data lists the same client under several accounts (e.g. FTPL SURFACE, FTPL, FTPL SB, FTPL CONSOL = Meesho). "
     "Step 1: where cl_cat names a client (FTPL, Flipkart, Amazon, Nykaa, Ajio, Myntra, JioMart, KartRocket / Kart Rocket, Shiprocket, Nimbus, Nushop, HANDM, MamaEarth, FedEx) all its rows are combined into one client. "
     "Step 2: for cl_cat = Others / BFSI the account name is cleaned (seller-id prefix, '-do', service words such as SURFACE / EXPRESS / B2C / C2C / FRANCHISE / HEAVY / NDD / SDD, weight slabs such as 250GMS / 2KG, and account numbers removed) "
     "and brand rules join known variants (e.g. SNAPDEAL + SNAPDEALRL, MOSAIC / MOSAIC1 / MOSAICWELLNESS, all SHIPWAY / VELOCITY / GOEX accounts, AXIS BANK credit / debit / RTO)."),
    ("Ranking", "Each month is ranked separately on combined Total shipments. Month sheets also show Delivered, DTO, RTO, RTO %, share of month, cumulative share, the number of raw accounts combined and every raw account name."),
    ("Check", "Top 75 + all other clients = Delhivery month total in the raw data (check row = 0)."),
    ("Audit", "'Client Combination Map' lists every raw row and the client it was added to. 'All Combined Clients' gives the full ranking beyond 75."),
    ("Judgement calls", "SUPERSTORE BY NYKAA (Nykaa's B2B wholesale arm) is kept separate from Nykaa because the source tags it Others, not Nykaa. "
     "H&M = HANDM SURFACE + HANDM EXPRESS only; HANDMADE accounts (tagged HANDM in the source) are not H&M and are shown separately as 'Handmade'. "
     "CLOUD, CLOUD9 and CLOUD13 are different clients and are kept separate. "
     "Aggregator / platform accounts (Shiprocket, KartRocket, Nimbus, Shipway, Velocity etc.) are shown as one client each, as they appear in the data."),
]
for i, (a, b) in enumerate(notes, start=4):
    ws.cell(i, 1, a).font = Font(bold=True)
    ws.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[i].height = 80 if len(b) > 250 else 35

# ---- Summary side by side
ws = wb.create_sheet("Top 75 Summary")
heads = ["Rank"]
for m in months:
    heads += [f"{m} Client", f"{m} Shipments (Lakh)", f"{m} Share of Month"]
title(ws, "Top 75 Delhivery Clients - Month-wise Ranking (Shipments in Lakh)",
      "Clients combined across all their raw accounts before ranking. Shares are of the full Delhivery month total.", len(heads))
hdr(ws, 4, heads, [7] + [30, 14, 12] * 3)
for i in range(TOP):
    r = 5 + i
    ws.cell(r, 1, i + 1)
    for k, m in enumerate(months):
        df, g = data[m]
        c0 = 2 + 3 * k
        ws.cell(r, c0, g.Client[i])
        ws.cell(r, c0 + 1, g.Total[i] / LAKH).number_format = "#,##0.00"
        ws.cell(r, c0 + 2, g.Total[i] / df.Total.sum()).number_format = "0.0%"
r = 5 + TOP
for lab, fn in [("Top 75 total", lambda df, g: g.Total[:TOP].sum()),
                ("All other clients", lambda df, g: g.Total[TOP:].sum()),
                ("Delhivery month total", lambda df, g: df.Total.sum())]:
    ws.cell(r, 1, lab).font = Font(bold=True)
    for k, m in enumerate(months):
        df, g = data[m]
        c0 = 2 + 3 * k
        ws.cell(r, c0 + 1, fn(df, g) / LAKH).number_format = "#,##0.00"
        ws.cell(r, c0 + 2, fn(df, g) / df.Total.sum()).number_format = "0.0%"
    for c in range(1, len(heads) + 1):
        ws.cell(r, c).fill = fill(GREEN)
    r += 1
ws.freeze_panes = "B5"

# ---- Month sheets
heads = ["Rank", "Client (combined)", "Source cl_cat", "Raw Accounts Combined", "Delivered (Lakh)", "DTO (Lakh)", "RTO (Lakh)",
         "Total Shipments (Lakh)", "RTO %", "Share of Month", "Cumulative Share", "Combining Basis", "Raw Account Names Combined (largest first)"]
for m in months:
    df, g = data[m]
    tot = df.Total.sum()
    ws = wb.create_sheet(f"{m} Top 75")
    title(ws, f"Delhivery Top 75 Clients - {m} (Lakh)",
          f"Ranked on combined Total shipments. Month total {tot / LAKH:,.2f} lakh across {len(df):,} raw accounts, combined into {len(g):,} clients.", len(heads))
    hdr(ws, 4, heads, [7, 30, 18, 12, 14, 12, 12, 16, 9, 11, 11, 34, 110])
    a, b, t = 5 + TOP, 6 + TOP, 7 + TOP
    for i in range(TOP):
        r = 5 + i
        s = g.iloc[i]
        for j, v in enumerate([i + 1, s.Client, s.Cats, int(s.Accounts), s.Delivered / LAKH, s.DTO / LAKH, s.RTO / LAKH], 1):
            ws.cell(r, j, v)
        ws.cell(r, 8, f"=E{r}+F{r}+G{r}")
        ws.cell(r, 9, f"=IFERROR(G{r}/H{r},0)")
        ws.cell(r, 10, f"=H{r}/$H${t}")
        ws.cell(r, 11, f"=SUM($H$5:H{r})/$H${t}")
        ws.cell(r, 12, s.Rule)
        ws.cell(r, 13, s.Names)
        for c in (5, 6, 7, 8):
            ws.cell(r, c).number_format = "#,##0.00"
        for c in (9, 10, 11):
            ws.cell(r, c).number_format = "0.0%"
    rest = g.iloc[TOP:]
    ws.cell(a, 2, "Top 75 total")
    for c in "EFGH":
        ws[f"{c}{a}"] = f"=SUM({c}5:{c}{4 + TOP})"
    ws.cell(b, 2, f"All other clients ({len(rest):,})")
    for c, col in zip("EFG", ["Delivered", "DTO", "RTO"]):
        ws[f"{c}{b}"] = rest[col].sum() / LAKH
    ws[f"H{b}"] = f"=E{b}+F{b}+G{b}"
    ws.cell(t, 2, "Delhivery month total (raw data)")
    for c in "EFGH":
        ws[f"{c}{t}"] = f"={c}{a}+{c}{b}"
    ws.cell(t + 1, 2, "Check: month total - raw data total (should be 0)")
    ws[f"H{t + 1}"] = f"=ROUND(H{t}-{tot / LAKH},6)"
    for rr in (a, b, t, t + 1):
        for c in range(1, len(heads) + 1):
            ws.cell(rr, c).fill = fill(YEL if rr == t + 1 else GREEN)
        ws.cell(rr, 2).font = Font(bold=True)
        for c in range(5, 9):
            ws.cell(rr, c).number_format = "#,##0.00"
        if rr != t + 1:
            ws.cell(rr, 9, f"=IFERROR(G{rr}/H{rr},0)").number_format = "0.0%"
            ws.cell(rr, 10, f"=H{rr}/$H${t}").number_format = "0.0%"
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:M{4 + TOP}"

# ---- All combined clients
ws = wb.create_sheet("All Combined Clients")
heads = ["Month", "Rank", "Client (combined)", "Source cl_cat", "Raw Accounts Combined", "Total Shipments (Lakh)", "Share of Month", "Total Shipments (Count)"]
title(ws, "All Combined Delhivery Clients - Full Ranking", "Every combined client per month (top 75 and beyond).", len(heads))
hdr(ws, 4, heads, [10, 7, 34, 18, 12, 16, 12, 16])
for m in months:
    df, g = data[m]
    tot = df.Total.sum()
    for s in g.itertuples():
        ws.append([m, s.Rank, s.Client, s.Cats, int(s.Accounts), s.Total / LAKH, s.Total / tot, int(s.Total)])
for row in ws.iter_rows(min_row=5, min_col=6, max_col=8):
    row[0].number_format = "#,##0.0000"
    row[1].number_format = "0.00%"
    row[2].number_format = "#,##0"
ws.freeze_panes = "D5"
ws.auto_filter.ref = f"A4:H{ws.max_row}"

# ---- Combination map
ws = wb.create_sheet("Client Combination Map")
heads = ["Month", "Raw Client Account (cl)", "Source cl_cat", "Combined Client", "Combining Basis", "Delivered", "DTO", "RTO", "Total"]
title(ws, "Client Combination Map - every raw row", "Which combined client each raw Delhivery account was added to (counts as in source).", len(heads))
hdr(ws, 4, heads, [10, 40, 16, 30, 40, 12, 12, 12, 12])
for m in months:
    df, _ = data[m]
    for s in df.itertuples():
        ws.append([m, s.cl, s.cl_cat, s.Client, s.Rule, int(s.Delivered), int(s.DTO), int(s.RTO), int(s.Total)])
ws.freeze_panes = "C5"
ws.auto_filter.ref = f"A4:I{ws.max_row}"

wb.save(OUT)
print("saved", OUT)
for m in months:
    _, g = data[m]
    print(m, [(c, round(v / LAKH, 2)) for c, v in zip(g.Client[:12], g.Total[:12])])
    print("   ranks 70-75:", [(c, round(v / LAKH, 2)) for c, v in zip(g.Client[69:75], g.Total[69:75])])
