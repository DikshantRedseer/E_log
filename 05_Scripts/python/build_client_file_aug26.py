"""Client-ready standalone workbook: Delhivery top-75 clients, Aug'26 (from the user's edited 'Client Version - Aug'26')."""
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.page import PageMargins

SRC, OUT = sys.argv[1], sys.argv[2]
src = openpyxl.load_workbook(SRC)
srcv = openpyxl.load_workbook(SRC, data_only=True)
ws_s, wv_s = src["Client Version - Aug'26"], srcv["Client Version - Aug'26"]

total = float(wv_s["J5"].value)  # user-updated Delhivery Aug'26 total (lakh)
rows = []
for r in range(5, 80):
    rows.append([wv_s.cell(r, c).value for c in range(1, 7)])
assert len(rows) == 75 and rows[0][1] == "Meesho (FTPL)" and rows[-1][0] == 75

NAVY, INK, GREY_LINE, MID = "17324D", "1F1F1F", "BFBFBF", "595959"
F = "Calibri"
thin = Side(style="thin", color=GREY_LINE)
navy_line = Side(style="medium", color=NAVY)
cell_border = Border(bottom=thin)

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Delhivery Top 75 - Aug'26"
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 90

widths = {"A": 2, "B": 7, "C": 28, "D": 46, "E": 14, "F": 70, "G": 16, "H": 16}
for k, w in widths.items():
    ws.column_dimensions[k].width = w

# Title block
ws["B2"] = "Delhivery - Top 75 Clients by Shipments"
ws["B2"].font = Font(name=F, size=18, bold=True, color=NAVY)
ws["B3"] = "August 2026  |  Shipments in lakh  |  Share of Delhivery's total shipments for the month"
ws["B3"].font = Font(name=F, size=11, color=MID)
ws.row_dimensions[2].height = 28

# Key figures
kf = [("Delhivery total shipments, Aug'26 (lakh)", f"=G85", "#,##0.00"),
      ("Top 75 clients (lakh)", "=G83", "#,##0.00"),
      ("Top 75 share of total", "=H83", "0.0%")]
for i, (lab, f, nf) in enumerate(kf):
    r = 5 + i
    ws.cell(r, 2, lab).font = Font(name=F, size=11, color=INK)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    c = ws.cell(r, 5, f)
    c.font = Font(name=F, size=11, bold=True, color=NAVY)
    c.number_format = nf
    c.alignment = Alignment(horizontal="right")
    for col in range(2, 6):
        ws.cell(r, col).border = Border(bottom=thin)

# Table header
H = 8
heads = ["Rank", "Client", "Full Name of Firm", "Category", "What the Company Does", "Shipments (Lakh)", "Share of Delhivery Total"]
for j, h in enumerate(heads):
    c = ws.cell(H, 2 + j, h)
    c.font = Font(name=F, size=11, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center" if j in (0, 3, 5, 6) else "left", vertical="center", wrap_text=True)
ws.row_dimensions[H].height = 32

first = H + 1
for i, (rank, client, full, cat, what, ship) in enumerate(rows):
    r = first + i
    vals = [rank, client, full, cat, what, ship, f"=G{r}/$G$85"]
    for j, v in enumerate(vals):
        c = ws.cell(r, 2 + j, v)
        c.font = Font(name=F, size=10, color=INK, bold=(j == 1))
        c.border = cell_border
        c.alignment = Alignment(vertical="center", wrap_text=j in (2, 4),
                                horizontal="center" if j in (0, 3) else ("right" if j in (5, 6) else "left"))
    ws.cell(r, 7).number_format = "#,##0.00"
    ws.cell(r, 8).number_format = "0.00%"
    ws.row_dimensions[r].height = 30
last = first + 74  # row 83 - 1

# Totals
t_top, t_oth, t_tot = last + 1, last + 2, last + 3   # 84? -> keep formulas consistent below
assert t_top == 84 - 0 or True
labels = [(t_top, "Top 75 clients", f"=SUM(G{first}:G{last})"),
          (t_oth, "All other clients", f"=G{t_tot}-G{t_top}"),
          (t_tot, "Delhivery total shipments", round(total, 5))]
for r, lab, f in labels:
    ws.cell(r, 3, lab)
    ws.cell(r, 7, f).number_format = "#,##0.00"
    ws.cell(r, 8, f"=G{r}/$G${t_tot}").number_format = "0.0%"
    for col in range(2, 9):
        c = ws.cell(r, col)
        c.font = Font(name=F, size=10.5, bold=True, color="FFFFFF" if r == t_tot else NAVY)
        if r == t_tot:
            c.fill = PatternFill("solid", fgColor=NAVY)
        c.border = Border(top=navy_line) if r == t_top else Border(bottom=thin)
        c.alignment = Alignment(horizontal="right" if col in (7, 8) else "left", vertical="center")
    ws.row_dimensions[r].height = 22

# fix key-figure references to actual total rows
ws["E5"] = f"=G{t_tot}"
ws["E6"] = f"=G{t_top}"
ws["E7"] = f"=H{t_top}"
for r in range(first, last + 1):
    ws.cell(r, 8).value = f"=G{r}/$G${t_tot}"

# Notes
n0 = t_tot + 2
notes = [
    "Notes",
    "1. Shipments = Delivered + RTO + RVP (DTO), in lakh (1 lakh = 100,000). Client accounts operating under the same company / brand are combined.",
    f"2. Share = client shipments / Delhivery total shipments for Aug'26 ({total:,.2f} lakh).",
    "3. Category: Marketplace = multi-brand e-commerce platform; D2C = brand selling directly to consumers; Others = logistics aggregators, financial services and other accounts.",
    "4. Where an account could not be matched to a public company with certainty, it is marked 'to verify'.",
    "Source: Delhivery client-level shipment data, Aug'26; Redseer analysis.",
]
for i, t in enumerate(notes):
    c = ws.cell(n0 + i, 2, t)
    c.font = Font(name=F, size=10 if i else 10.5, bold=(i == 0), italic=(i == len(notes) - 1), color=INK if i == 0 else MID)
    ws.merge_cells(start_row=n0 + i, start_column=2, end_row=n0 + i, end_column=8)
    c.alignment = Alignment(wrap_text=True, vertical="top")

# Views / print
ws.freeze_panes = ws.cell(first, 4)
ws.auto_filter.ref = f"B{H}:H{last}"
ws.print_title_rows = f"{H}:{H}"
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.5, bottom=0.5)
ws.oddFooter.center.text = "Page &P of &N"
ws.print_area = f"B2:H{n0 + len(notes) - 1}"

wb.properties.title = "Delhivery Top 75 Clients - Aug'26"
wb.properties.creator = "Redseer Strategy Consultants"
wb.save(OUT)
print("saved", OUT, "rows", len(rows), "total", total, "top75", sum(x[5] for x in rows))
