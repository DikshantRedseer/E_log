"""1) Rebuild Jul'26 / Sep'26 tabs in the exact layout + design of the user's Aug'26 tab.
2) Fill 'Full name of firms' (AH) and 'Company App/ Website' (AI) on all three tabs.
3) Add a client-facing 'Client Version - Aug'26' sheet (share on E-Logistics master Delhivery total)."""
import copy, os, sys, shutil
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # project root (05_Scripts/python -> root)
os.chdir(ROOT)

SRC = sys.argv[1]          # readable copy of the Final workbook
OUT = sys.argv[2]          # where to save
MASTER = "01_Inputs/Demand & Masters/E-Logistics Master Sheet - Oct26.xlsx"
fill = lambda c: PatternFill("solid", fgColor=c)

# ---------------- full legal name + website / app ----------------
# (full name, website, app); "To verify" where the account could not be matched to a public company
FIRMS = {
    "Meesho (FTPL)": ("Fashnear Technologies Pvt Ltd (Meesho)", "Yes", "Yes"),
    "Flipkart": ("Flipkart Internet Pvt Ltd", "Yes", "Yes"),
    "Amazon": ("Amazon Seller Services Pvt Ltd", "Yes", "Yes"),
    "Nykaa": ("FSN E-Commerce Ventures Ltd (Nykaa)", "Yes", "Yes"),
    "Ajio": ("Reliance Retail Ltd (AJIO)", "Yes", "Yes"),
    "KartRocket": ("Bigfoot Retail Solutions Pvt Ltd (Shiprocket / KartRocket)", "Yes", "Yes"),
    "Shiprocket": ("Bigfoot Retail Solutions Pvt Ltd (Shiprocket)", "Yes", "Yes"),
    "Sr Bfsi": ("Bigfoot Retail Solutions Pvt Ltd (Shiprocket BFSI account)", "Yes", "Yes"),
    "Snapdeal": ("AceVector Ltd (Snapdeal)", "Yes", "Yes"),
    "Myntra": ("Myntra Designs Pvt Ltd", "Yes", "Yes"),
    "JioMart": ("Reliance Retail Ltd (JioMart)", "Yes", "Yes"),
    "Purplle": ("Manash Lifestyle Pvt Ltd (Purplle)", "Yes", "Yes"),
    "FirstCry": ("Brainbees Solutions Ltd (FirstCry)", "Yes", "Yes"),
    "Tata 1mg": ("Tata 1mg Technologies Pvt Ltd", "Yes", "Yes"),
    "Apollo": ("Apollo HealthCo Ltd (Apollo 24|7)", "Yes", "Yes"),
    "H&M": ("H & M Hennes & Mauritz Retail Pvt Ltd", "Yes", "Yes"),
    "Zara": ("Inditex Trent Retail India Pvt Ltd (Zara)", "Yes", "Yes"),
    "Mamaearth": ("Honasa Consumer Ltd (Mamaearth)", "Yes", "Yes"),
    "mCaffeine": ("PEP Technologies Pvt Ltd (mCaffeine)", "Yes", "Yes"),
    "Dfs Plumgoodness": ("Pureplay Skin Sciences (India) Pvt Ltd (Plum)", "Yes", "Yes"),
    "Superstore By Nykaa": ("FSN E-Commerce Ventures Ltd group (Superstore by Nykaa, B2B)", "Yes", "Yes"),
    "Tira Beauty": ("Reliance Retail Ltd (Tira Beauty)", "Yes", "Yes"),
    "Shein": ("Reliance Retail Ltd (Shein India, licensed)", "Yes", "Yes"),
    "Naaptol": ("Naaptol Online Shopping Pvt Ltd", "Yes", "Yes"),
    "HealthKart": ("Bright Lifecare Pvt Ltd (HealthKart)", "Yes", "Yes"),
    "Herbalife": ("Herbalife International India Pvt Ltd", "Yes", "Yes"),
    "CRED": ("Dreamplug Technologies Pvt Ltd (CRED)", "Yes", "Yes"),
    "Axis Bank": ("Axis Bank Ltd", "Yes", "Yes"),
    "SBI Card": ("SBI Cards and Payment Services Ltd", "Yes", "Yes"),
    "PhonePe": ("PhonePe Ltd", "Yes", "Yes"),
    "Paytm": ("One 97 Communications Ltd (Paytm)", "Yes", "Yes"),
    "Physics Wallah": ("PhysicsWallah Ltd", "Yes", "Yes"),
    "Lenskart": ("Lenskart Solutions Ltd", "Yes", "Yes"),
    "boAt": ("Imagine Marketing Ltd (boAt)", "Yes", "Yes"),
    "Fnp": ("Ferns N Petals Pvt Ltd", "Yes", "Yes"),
    "Fynd": ("Shopsense Retail Technologies Ltd (Fynd)", "Yes", "Yes"),
    "Mosaic Wellness": ("Mosaic Wellness Pvt Ltd (Man Matters, Be Bodywise, Little Joys)", "Yes", "Yes"),
    "Discover Pilgrim": ("Heavenly Secrets Pvt Ltd (Pilgrim)", "Yes", "Yes"),
    "Bombay Shaving Co": ("Visage Lines Personal Care Pvt Ltd (Bombay Shaving Company)", "Yes", "No"),
    "The Souled Store": ("The Souled Store Pvt Ltd", "Yes", "Yes"),
    "Arvindinternet": ("Arvind Fashions Ltd group (Arvind Internet - NNNOW)", "Yes", "Yes"),
    "Delhivery Direct": ("Delhivery Ltd (Delhivery Direct)", "Yes", "Yes"),
    "FedEx": ("FedEx Express Transportation and Supply Chain Services (India) Pvt Ltd", "Yes", "Yes"),
    "Nimbus": ("NimbusPost Pvt Ltd", "Yes", "Yes"),
    "iThink Logistics": ("iThink Logistics Quick Services (iThink Logistics)", "Yes", "No"),
    "Shipway": ("Shipway Technology Pvt Ltd", "Yes", "No"),
    "Tensor": ("Tensor Logistics Pvt Ltd", "To verify", "No"),
    "Exyte": ("Exyte Solutions Pvt Ltd", "To verify", "No"),
    "Traya": ("Traya Health (legal entity to verify)", "Yes", "Yes"),
    "Hopscotch": ("Hopscotch (legal entity to verify)", "Yes", "Yes"),
    "Smytten": ("Smytten (legal entity to verify)", "Yes", "Yes"),
    "Savana": ("Savana (legal entity to verify)", "Yes", "Yes"),
    "Newme": ("Newme (legal entity to verify)", "Yes", "Yes"),
    "Hyphen": ("Hyphen (legal entity to verify)", "Yes", "No"),
    "Nushop": ("Nushop (legal entity to verify)", "No", "Yes"),
    "Prozo": ("Prozo (legal entity to verify)", "Yes", "No"),
    "Wareiq": ("WareIQ (legal entity to verify)", "Yes", "No"),
    "RapidShyp": ("RapidShyp (legal entity to verify)", "Yes", "No"),
    "Shipmozo": ("Shipmozo (legal entity to verify)", "Yes", "No"),
    "Selloship": ("Selloship (legal entity to verify)", "Yes", "No"),
    "Gharsoaps": ("Ghar Soaps (legal entity to verify)", "Yes", "No"),
    "Sudathi": ("Sudathi (legal entity to verify)", "Yes", "No"),
    "Sanyasi": ("Sanyasi Ayurveda (legal entity to verify)", "To verify", "No"),
    "Incnut": ("Incnut Digital (legal entity to verify)", "To verify", "No"),
    "Scalemint": ("Scalemint (legal entity to verify)", "To verify", "No"),
    "Ongrid": ("Possibly Handy Online Solutions Pvt Ltd (OnGrid) - to verify", "To verify", "To verify"),
    "SHP": ("Possibly Saarvasri Herbs Pvt Ltd (SHPL) - to verify", "To verify", "To verify"),
    "Zerakimarketingllp [seller fb8428]": ("Zeraki Marketing LLP", "No", "No"),
    "Shipfast": ("Shipfast (legal entity to verify)", "To verify", "To verify"),
    "Velocity": ("Velocity Shipping (legal entity to verify)", "To verify", "To verify"),
    "GoEx": ("GoEx (legal entity to verify)", "To verify", "To verify"),
    "EF Logistics": ("EF Logistics (courier franchise - legal entity to verify)", "To verify", "To verify"),
    "Ketch": ("Ketch (legal entity to verify)", "Yes", "To verify"),
}
UNIDENTIFIED = ("Not identified from account name", "To verify", "To verify")


def firm(name):
    return FIRMS.get(name, UNIDENTIFIED)


src = openpyxl.load_workbook(SRC)
vals = openpyxl.load_workbook(SRC, data_only=True)
aug = src["Aug'26 Top 75"]
NCOL = 35  # A..AI

# Aug-tab design (template)
widths = {k: (d.width, d.hidden) for k, d in aug.column_dimensions.items()}
heights = {r: aug.row_dimensions[r].height for r in range(1, aug.max_row + 1)}
style_of = lambda c: (copy.copy(c.font), copy.copy(c.fill), copy.copy(c.border), copy.copy(c.alignment), c.number_format, copy.copy(c.protection))


def apply(cell, st, keep_fill=False):
    f, fl, b, a, nf, p = st
    cell.font, cell.border, cell.alignment, cell.number_format, cell.protection = copy.copy(f), copy.copy(b), copy.copy(a), nf, copy.copy(p)
    if not keep_fill:
        cell.fill = copy.copy(fl)


TPL_HDR = {c: style_of(aug.cell(3, c)) for c in range(1, NCOL + 1)}
TPL_DATA = {c: style_of(aug.cell(4, c)) for c in range(1, NCOL + 1)}
TPL_TOT = {r: {c: style_of(aug.cell(r, c)) for c in range(1, NCOL + 1)} for r in (79, 80, 81, 82)}
TPL_NOTE = {r: {c: style_of(aug.cell(r, c)) for c in range(1, 4)} for r in range(83, aug.max_row + 1)}
TPL_TITLE = style_of(aug["A1"])

OLD_TO_NEW = {}  # Jul/Sep old column -> Aug column (old X = what the company does, old Y..AG shift left by one)
for c in range(1, 24):
    OLD_TO_NEW[c] = c
OLD_TO_NEW[24] = 33          # X -> AG
for c in range(25, 34):      # Y..AG -> X..AF
    OLD_TO_NEW[c] = c - 1


def rebuild(month, vis_col):
    old = src[f"{month} Top 75"]
    oldv = vals[f"{month} Top 75"]
    idx = src.sheetnames.index(old.title)
    new = src.create_sheet(f"__{month}", idx)
    # sheet-level design
    new.sheet_view.showGridLines = aug.sheet_view.showGridLines
    new.sheet_view.zoomScale = aug.sheet_view.zoomScale
    for k, (w, h) in widths.items():
        new.column_dimensions[k].width = w
        new.column_dimensions[k].hidden = h
    for r, h in heights.items():
        if h is not None:
            new.row_dimensions[r].height = h
    # title
    new["A1"] = old["A1"].value
    apply(new["A1"], TPL_TITLE)
    # header row from Aug, with month-specific W label
    for c in range(1, NCOL + 1):
        new.cell(3, c, aug.cell(3, c).value)
        apply(new.cell(3, c), TPL_HDR[c])
    if month == "Jul'26":
        new["W3"] = "Total Del. Shipment /Similar Web (Jul visits NA - Aug used)"
    # data rows 4..78
    for r in range(4, 79):
        for oc in range(1, 34):
            nc = OLD_TO_NEW[oc]
            o = old.cell(r, oc)
            v = o.value
            cell = new.cell(r, nc)
            if isinstance(v, str) and v.startswith("="):
                v = v.replace(f"AB{r}", f"AA{r}") if oc == 21 else v  # U =SUM(G,AB) -> =SUM(G,AA)
            cell.value = v
            apply(cell, TPL_DATA[nc])
            if oc == 32:  # old AF flag -> new AE keeps its status colour
                cell.fill = copy.copy(o.fill); cell.font = copy.copy(o.font)
        # W keeps red fill where flagged; B red where flagged
        for col in ("W", "B"):
            oc = openpyxl.utils.column_index_from_string(col)
            if old.cell(r, oc).fill.fgColor.rgb in ("00FFC7CE", "FFFFC7CE"):
                new.cell(r, oc).fill = fill("FFC7CE")
                if col == "W":
                    new.cell(r, oc).font = Font(name="Calibri", sz=11, bold=True, color="9C0006")
        # explicit formulas in the Aug column positions
        new[f"U{r}"] = f"=SUM(G{r},AA{r})"
        new[f"V{r}"] = f'=IFERROR(U{r}/N{r},"")'
        new[f"W{r}"] = (f'=IFERROR((G{r}/10)/IF(ISNUMBER(Q{r}),Q{r},R{r}),"")' if month == "Jul'26" else f'=IFERROR((G{r}/10)/{vis_col}{r},"")')
        key = f'"{month}|"&$B{r}'
        rng = lambda c: f"'XB Client Summary'!${c}$5:${c}$131"
        for col, sc in (("X", "D"), ("Z", "E"), ("AA", "F"), ("AB", "G"), ("AC", "H")):
            new[f"{col}{r}"] = f'=_xlfn.XLOOKUP({key},{rng("A")},{rng(sc)},"NA",0)'
        new[f"Y{r}"] = "NA"
        new[f"AD{r}"] = f'=IFERROR(U{r}/P{r},"")'
        # full name + website / app
        fn, web, app = firm(oldv[f"B{r}"].value)
        new[f"AH{r}"] = fn
        new[f"AI{r}"] = f"Website: {web} | App: {app}"
    # totals rows 79-82 (Delhivery part unchanged, XB part in new columns)
    for r in (79, 80, 81, 82):
        for oc in range(1, 24):
            new.cell(r, oc).value = old.cell(r, oc).value
        for c in range(1, NCOL + 1):
            apply(new.cell(r, c), TPL_TOT[r][c])
    new["W82"] = None
    xb81 = (oldv["Y81"].value, oldv["AA81"].value)  # old positions: Y = FW, AA = RVP
    new["X79"], new["Y79"], new["Z79"], new["AA79"], new["AB79"] = "=SUM(X4:X78)", "NA", "=SUM(Z4:Z78)", "=SUM(AA4:AA78)", "=IFERROR(Z79/AA79,0)"
    new["X80"], new["Y80"], new["Z80"], new["AA80"], new["AB80"] = "=X81-X79", "NA", "=Z81-Z79", "=X80+Z80", "=IFERROR(Z80/AA80,0)"
    new["X81"], new["Y81"], new["Z81"], new["AA81"], new["AB81"] = xb81[0], "NA", xb81[1], "=X81+Z81", "=IFERROR(Z81/AA81,0)"
    new["X82"] = "XB month total = XB Client Rollup (Expert)"
    # notes block below (copy the month's own notes text, Aug styles)
    for r in range(83, old.max_row + 1):
        for c in range(1, 4):
            v = old.cell(r, c).value
            if v is not None:
                new.cell(r, c, v)
            if r in TPL_NOTE:
                apply(new.cell(r, c), TPL_NOTE[r][c])
    # views / filter / CF like Aug
    new.freeze_panes = aug.freeze_panes
    if aug.auto_filter.ref:
        new.auto_filter.ref = aug.auto_filter.ref
    new.conditional_formatting.add("W4:W78", CellIsRule(operator="greaterThan", formula=["1"], fill=fill("FFC7CE"), font=Font(bold=True, color="9C0006")))
    new.conditional_formatting.add("W4:W78", CellIsRule(operator="between", formula=["0.2", "1"], fill=fill("FFEB9C"), font=Font(color="9C5700")))
    if month == "Sep'26":  # show this month's SimilarWeb column like Aug shows Aug
        new.column_dimensions["R"].hidden = True
        new.column_dimensions["S"].hidden = False
    title = old.title
    src.remove(old)
    new.title = title


rebuild("Jul'26", "Q")
rebuild("Sep'26", "S")

# Aug: fill AH / AI in place (layout already the user's)
for r in range(4, 79):
    fn, web, app = firm(vals["Aug'26 Top 75"][f"B{r}"].value)
    aug[f"AH{r}"] = fn
    aug[f"AI{r}"] = f"Website: {web} | App: {app}"
    for col in ("AH", "AI"):
        apply(aug[f"{col}{r}"], TPL_DATA[openpyxl.utils.column_index_from_string(col)])
for col in ("AH", "AI"):  # give the two new headers the same border as the rest of the header row
    aug[f"{col}3"].border = copy.copy(aug["AG3"].border)
    aug[f"{col}3"].alignment = copy.copy(aug["AG3"].alignment)
aug.column_dimensions["AH"].width = 46
aug.column_dimensions["AI"].width = 26
for name in ("Jul'26 Top 75", "Sep'26 Top 75"):
    src[name].column_dimensions["AH"].width = 46
    src[name].column_dimensions["AI"].width = 26

# ---------------- client version: Aug'26 ----------------
m = openpyxl.load_workbook(MASTER, data_only=True, read_only=True)["Delhivery"]
rows = list(m.iter_rows(min_row=1, max_row=30, values_only=True))
hcol = [j for j, v in enumerate(rows[0]) if isinstance(v, str) and v.strip() == "Aug'26"][0]
tot_row = [r for r in rows if r[1] == "Total Shipments" and r[2] == "Industry Size"][0]
del_total_mn = float(tot_row[hcol])
del_total_lakh = del_total_mn * 10
print("Delhivery Aug'26 total (master):", del_total_mn, "Mn")

CV = "Client Version - Aug'26"
if CV in src.sheetnames:
    del src[CV]
cv = src.create_sheet(CV, 0)
av = vals["Aug'26 Top 75"]
cv.sheet_view.showGridLines = False
heads = ["Rank", "Client", "Full Name of Firm", "Category", "What the Company Does", "Delhivery Shipments Aug'26 (Lakh)", "Share of Delhivery Total Shipments (%)"]
widths_cv = [7, 26, 48, 16, 80, 20, 20]
cv["A1"] = "Delhivery - Top 75 Clients, Aug'26"
apply(cv["A1"], TPL_TITLE)
cv.merge_cells("A1:G1")
cv["A2"] = (f"Shipments = Delivered + RTO + RVP (lakh). Share = client shipments / Delhivery total shipments for Aug'26 of "
            f"{del_total_lakh:,.2f} lakh ({del_total_mn:.2f} Mn) from the E-Logistics Master Sheet (Delhivery, Total Shipments).")
cv["A2"].font = Font(name="Calibri", sz=10, italic=True, color="404040")
cv["A2"].alignment = Alignment(wrap_text=True, vertical="top")
cv.merge_cells("A2:G2")
cv.row_dimensions[2].height = 32
for j, h in enumerate(heads, 1):
    c = cv.cell(4, j, h)
    apply(c, TPL_HDR[3 if j > 2 else j])
    c.alignment = Alignment(horizontal="center" if j >= 6 else "left", vertical="center", wrap_text=True)
    cv.column_dimensions[openpyxl.utils.get_column_letter(j)].width = widths_cv[j - 1]
cv.row_dimensions[4].height = 38
cv["J4"] = "Delhivery total Aug'26 (Lakh) - E-Logistics Master"
cv["J4"].font = Font(name="Calibri", sz=9, italic=True, color="595959")
cv["J5"] = round(del_total_lakh, 5)
cv["J5"].number_format = "#,##0.00"; cv["J5"].font = Font(name="Calibri", sz=11, bold=True)
cv.column_dimensions["J"].width = 30
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
first = 5
for i, r in enumerate(range(4, 79)):
    rr = first + i
    name = av[f"B{r}"].value
    cat = av[f"C{r}"].value
    if cat in (None, "null"):
        cat = {"Jiffyworld500Surface": "Others", "EF Logistics": "Others", "Swift": "Others", "Itl": "Others", "Sanyasi": "D2C",
               "Selloship": "Others", "Lenskart": "D2C"}.get(name, "Others")
    what = av[f"AG{r}"].value or ""
    g = av[f"G{r}"].value
    row = [i + 1, name, firm(name)[0], cat, what, g, f"=F{rr}/$J$5"]
    for j, v in enumerate(row, 1):
        c = cv.cell(rr, j, v)
        c.font = Font(name="Calibri", sz=11)
        c.border = box
        c.alignment = Alignment(vertical="top", wrap_text=j in (3, 5), horizontal="center" if j in (1, 6, 7) else "left")
    cv.cell(rr, 6).number_format = "#,##0.00"
    cv.cell(rr, 7).number_format = "0.0%"
    if i % 2:
        for j in range(1, 8):
            cv.cell(rr, j).fill = fill("F2F5F9")
last = first + 74
t1, t2, t3 = last + 1, last + 2, last + 3
lines = [(t1, "Top 75 clients", f"=SUM(F{first}:F{last})"), (t2, "All other clients", f"=F{t3}-F{t1}"), (t3, "Delhivery total shipments (E-Logistics Master)", "=J5")]
for rr, lab, f in lines:
    cv.cell(rr, 2, lab)
    cv.cell(rr, 6, f).number_format = "#,##0.00"
    cv.cell(rr, 7, f"=F{rr}/$J$5").number_format = "0.0%"
    for j in range(1, 8):
        c = cv.cell(rr, j)
        c.fill = fill("E2F0D9"); c.font = Font(name="Calibri", sz=11, bold=True); c.border = box
        c.alignment = Alignment(horizontal="center" if j in (6, 7) else "left")
cv.cell(t3 + 2, 1, "Source: Delhivery client-level Expert data, Aug'26 (client accounts combined); Delhivery total shipments from the E-Logistics Master Sheet. "
                   "Client shipments are from raw Expert data, so 'All other clients' is the master total less the top 75.")
cv.cell(t3 + 2, 1).font = Font(name="Calibri", sz=9, italic=True, color="595959")
cv.merge_cells(start_row=t3 + 2, start_column=1, end_row=t3 + 2, end_column=7)
cv.freeze_panes = "C5"
cv.auto_filter.ref = f"A4:G{last}"
src.active = 0

src.save(OUT)
print("saved", OUT)
