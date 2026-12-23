"""Write the improved Supply x Demand matrices (v2) to a new tab 'SupplyXDemand_v2' via Excel COM."""
import os, sys, json
import win32com.client as win32
from openpyxl.utils import get_column_letter as gl

T = os.environ["TEMP"]
TARGET = sys.argv[1]
V = json.load(open(os.path.join(T, "sxd_v2.json")))
ROWS, out = V["rows"], V["out"]
MONTHS = ["Nov'25", "Dec'25", "Jan'26", "Feb'26", "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26", "Sep'26", "Oct'26"]
DS = "'Demand_Shipped U 141025'"
DEM_ROW = {"Meesho": 161, "Ajio": 162, "Nykaa Group": 166, "Flipkart": 164, "Myntra": 165, "Amazon": 163}
SUP_ROW = {"sfx": 240, "bd": 242, "valmo": 244, "ekart": 245, "ats": 243}
CARR = [("del", "Delhivery"), ("xb", "XpressBees"), ("sfx", "Shadowfax"), ("bd", "BlueDart"), ("valmo", "Valmo"), ("ekart", "Ekart"), ("ats", "ATS"), ("oth", "Others 3PL")]
NAVY, GREY, BLUE_IN, CHK = 0x4D3217, 0xF2F2F2, 0xC00000, 0x006100  # BGR for COM
W = 12  # columns per block: label, Total, 8 carriers, checker, gap

xl = win32.DispatchEx("Excel.Application")
xl.Visible = False; xl.DisplayAlerts = False; xl.ScreenUpdating = False
try:
    wb = xl.Workbooks.Open(TARGET, UpdateLinks=0)
    names = [s.Name for s in wb.Worksheets]
    if "SupplyXDemand_v2" in names:
        wb.Worksheets("SupplyXDemand_v2").Delete()
    ws = wb.Worksheets.Add(After=wb.Worksheets("SupplyXDemand_VF"))
    ws.Name = "SupplyXDemand_v2"
    xl.ActiveWindow.DisplayGridlines = False
    ws.Cells.Font.Name = "Calibri"; ws.Cells.Font.Size = 10
    # ---- notes
    notes = [
        "Supply x Demand 2x2 - v2 (improved): Nov'25 - Oct'26, shipments in Mn",
        "Demand (rows): 'Demand_Shipped U 141025' rows 161-166 and 172 (= Redseer Benchmarks 'Total Shipments - elogistics'); Shopsy = Demand_vF row 16; 'Others - ecom, D2C' = total less named players.",
        "Captive split into 3 columns tied to their benchmark totals: Valmo (row 244) -> Meesho only; ATS (row 243) -> Amazon only; Ekart (row 245) -> Flipkart, Shopsy, Myntra (split on the Oct'26 pattern). Captive shares therefore equal the benchmark exactly.",
        "Delhivery / XpressBees = Expert client data, Marketplace + B2C only (B2B and Others excluded). Delhivery total = column sum; its 'Others - ecom, D2C' is the last lever when supply > demand.",
        "Shadowfax (row 240) and BlueDart (row 242) are the only flexible columns: totals fixed, client split starts from the Oct'26 pattern and is fitted to the room left in each row. Others 3PL = residual. All checkers = 0.",
        "Blue font = typed input (fitted share); black = formula. Below each matrix: benchmark captive check and each carrier's client mix (sense check).",
    ]
    for i, t in enumerate(notes):
        c = ws.Cells(1 + i, 1); c.Value = t
        c.Font.Bold = (i == 0); c.Font.Size = 14 if i == 0 else 9
        if i == 0: c.Font.Color = NAVY
    top = 9
    for b, m in enumerate(MONTHS):
        o = out[m]; D = o["dem"]
        c0 = 1 + W * b
        L = lambda k: gl(c0 + k)
        lab, tot = L(0), L(1)
        cc = {k: L(2 + j) for j, (k, _) in enumerate(CARR)}
        ck = L(10)
        dsc, dvf = o["ds_col"], o["dvf_col"]
        r_h, r_t = top, top + 1          # header, totals
        r1 = top + 2                     # first client row (8 rows)
        r_ck = r1 + 8
        s_h, s_t = r_ck + 2, r_ck + 3    # share header, share totals
        s1 = s_t + 1
        s_ck = s1 + 8
        b_h = s_ck + 2                   # benchmark check
        x_h = b_h + 6                    # carrier client mix
        # ---------- shipments matrix
        hdr = [m, "Total"] + [n for _, n in CARR] + ["Checker"]
        for j, h in enumerate(hdr):
            ws.Range(f"{L(j)}{r_h}").Value = h
        rng = ws.Range(f"{lab}{r_h}:{ck}{r_h}"); rng.Font.Bold = True; rng.Font.Color = 0xFFFFFF; rng.Interior.Color = NAVY
        ws.Range(f"{lab}{r_t}").Value = "Shipments (Mn)"
        ws.Range(f"{tot}{r_t}").Formula = f"={DS}!{dsc}172"
        ws.Range(f"{cc['del']}{r_t}").Formula = f"=SUM({cc['del']}{r1}:{cc['del']}{r1+7})"
        ws.Range(f"{cc['xb']}{r_t}").Value = round(o["xb_mk"], 6)
        for k in SUP_ROW:
            ws.Range(f"{cc[k]}{r_t}").Formula = f"={DS}!{dsc}{SUP_ROW[k]}"
        ws.Range(f"{cc['oth']}{r_t}").Formula = f"=SUM({cc['oth']}{r1}:{cc['oth']}{r1+7})"
        ws.Range(f"{ck}{r_t}").Formula = f"={tot}{r_t}-SUM({cc['del']}{r_t}:{cc['oth']}{r_t})"
        ws.Range(f"{lab}{r_t}:{ck}{r_t}").Font.Bold = True
        for i, name in enumerate(ROWS):
            r, rs = r1 + i, s1 + i
            ws.Range(f"{lab}{r}").Value = name
            ws.Range(f"{tot}{r}").Formula = f"={tot}{rs}"
            for k, _ in CARR:
                ws.Range(f"{cc[k]}{r}").Formula = f"=${tot}{r}*{cc[k]}{rs}"
            ws.Range(f"{ck}{r}").Formula = f"={tot}{r}-SUM({cc['del']}{r}:{cc['oth']}{r})"
        ws.Range(f"{lab}{r_ck}").Value = "Checker"
        for col in [tot] + [cc[k] for k, _ in CARR] + [ck]:
            ws.Range(f"{col}{r_ck}").Formula = f"=SUM({col}{r1}:{col}{r1+7})-{col}{r_t}"
        ws.Range(f"{lab}{r_ck}:{ck}{r_ck}").Font.Italic = True
        ws.Range(f"{tot}{r_t}:{ck}{r_ck}").NumberFormat = "#,##0.00"
        # ---------- share matrix
        for j, h in enumerate(hdr):
            ws.Range(f"{L(j)}{s_h}").Value = h if j else f"{m} - share of client"
        rng = ws.Range(f"{lab}{s_h}:{ck}{s_h}"); rng.Font.Bold = True; rng.Font.Color = 0xFFFFFF; rng.Interior.Color = NAVY
        ws.Range(f"{lab}{s_t}").Value = "Shipments (Mn)"
        for col in [tot] + [cc[k] for k, _ in CARR]:
            ws.Range(f"{col}{s_t}").Formula = f"={col}{r_t}"
        ws.Range(f"{ck}{s_t}").Formula = f"=SUM({cc['del']}{s_t}:{cc['oth']}{s_t})-{tot}{s_t}"
        ws.Range(f"{tot}{s_t}:{ck}{s_t}").NumberFormat = "#,##0.00"
        ws.Range(f"{lab}{s_t}:{ck}{s_t}").Font.Bold = True
        A = o["amt"]
        for i, name in enumerate(ROWS):
            rs = s1 + i
            ws.Range(f"{lab}{rs}").Value = name
            if name in DEM_ROW:
                ws.Range(f"{tot}{rs}").Formula = f"={DS}!{dsc}{DEM_ROW[name]}"
            elif name == "Shopsy":
                ws.Range(f"{tot}{rs}").Formula = f"='Demand_vF'!{dvf}16"
            else:
                ws.Range(f"{tot}{rs}").Formula = f"={tot}{s_t}-SUM({tot}{s1}:{tot}{s1+6})"
            # Expert carriers: amount / demand
            for k in ("del", "xb"):
                a = A[k][i]
                ws.Range(f"{cc[k]}{rs}").Formula = f"={a:.6f}/{tot}{rs}" if a else "=0"
            # captive tied to benchmark totals
            ws.Range(f"{cc['valmo']}{rs}").Formula = f"={cc['valmo']}{s_t}/{tot}{rs}" if name == "Meesho" else "=0"
            ws.Range(f"{cc['ats']}{rs}").Formula = f"={cc['ats']}{s_t}/{tot}{rs}" if name == "Amazon" else "=0"
            wkey = str(i)
            if wkey in o["ek_w"]:
                ws.Range(f"{cc['ekart']}{rs}").Formula = f"={cc['ekart']}{s_t}*{o['ek_w'][wkey]:.8f}/{tot}{rs}"
            else:
                ws.Range(f"{cc['ekart']}{rs}").Formula = "=0"
            # flexible carriers: fitted shares (inputs)
            for k in ("sfx", "bd"):
                c = ws.Range(f"{cc[k]}{rs}")
                c.Value = round(A[k][i] / D[i], 8) if D[i] else 0
                c.Font.Color = BLUE_IN
            ws.Range(f"{cc['oth']}{rs}").Formula = f"=1-SUM({cc['del']}{rs}:{cc['ats']}{rs})"
            ws.Range(f"{ck}{rs}").Formula = f"=ROUND(SUM({cc['del']}{rs}:{cc['oth']}{rs}),6)=1"
        ws.Range(f"{tot}{s1}:{tot}{s1+7}").NumberFormat = "#,##0.00"
        ws.Range(f"{cc['del']}{s1}:{cc['oth']}{s1+7}").NumberFormat = "0.0%"
        # ---------- benchmark captive check
        ws.Range(f"{lab}{b_h}").Value = "Captive check"
        for j, h in enumerate(["Benchmark", "Matrix", "Diff (pp)"]):
            ws.Range(f"{L(1+j)}{b_h}").Value = h
        rng = ws.Range(f"{lab}{b_h}:{L(3)}{b_h}"); rng.Font.Bold = True; rng.Interior.Color = GREY
        fk, sh, my, mi, am = s1 + 3, s1 + 4, s1 + 5, s1, s1 + 6
        checks = [
            ("Valmo / Meesho", f"={DS}!{dsc}244/{tot}{mi}", f"={cc['valmo']}{mi}"),
            ("ATS / Amazon", f"={DS}!{dsc}243/{tot}{am}", f"={cc['ats']}{am}"),
            ("Ekart / (FK+Myntra)", f"={DS}!{dsc}245/({tot}{fk}+{tot}{my})", f"=SUMPRODUCT({tot}{fk}:{tot}{my},{cc['ekart']}{fk}:{cc['ekart']}{my})/({tot}{fk}+{tot}{my})"),
            ("Ekart / (FK+Myntra+Shopsy)", f"={DS}!{dsc}245/({tot}{fk}+{tot}{sh}+{tot}{my})", f"=SUMPRODUCT({tot}{fk}:{tot}{my},{cc['ekart']}{fk}:{cc['ekart']}{my})/({tot}{fk}+{tot}{sh}+{tot}{my})"),
        ]
        for i, (lbl, fb, fm) in enumerate(checks):
            r = b_h + 1 + i
            ws.Range(f"{lab}{r}").Value = lbl
            ws.Range(f"{L(1)}{r}").Formula = fb
            ws.Range(f"{L(2)}{r}").Formula = fm
            ws.Range(f"{L(3)}{r}").Formula = f"=({L(2)}{r}-{L(1)}{r})*100"
            ws.Range(f"{L(1)}{r}:{L(2)}{r}").NumberFormat = "0.0%"
            ws.Range(f"{L(3)}{r}").NumberFormat = "0.0"
        # ---------- carrier client mix
        ws.Range(f"{lab}{x_h}").Value = f"{m} - carrier client mix (% of carrier volume)"
        for j, (k, nme) in enumerate(CARR):
            ws.Range(f"{cc[k]}{x_h}").Value = nme
        rng = ws.Range(f"{lab}{x_h}:{ck}{x_h}"); rng.Font.Bold = True; rng.Interior.Color = GREY
        for i, name in enumerate(ROWS):
            r = x_h + 1 + i
            ws.Range(f"{lab}{r}").Value = name
            for k, _ in CARR:
                ws.Range(f"{cc[k]}{r}").Formula = f"=IFERROR({cc[k]}{r1+i}/{cc[k]}{r_t},0)"
        ws.Range(f"{cc['del']}{x_h+1}:{cc['oth']}{x_h+8}").NumberFormat = "0%"
        # ---------- sense checks vs public filings / benchmarks
        k_h = x_h + 10
        for j, h in enumerate(["Sense check", "Value", "Low", "High", "Status", "Reference"]):
            ws.Range(f"{L(j)}{k_h}").Value = h
        rng = ws.Range(f"{lab}{k_h}:{L(10)}{k_h}"); rng.Font.Bold = True; rng.Interior.Color = GREY
        sfxc, mrow = cc['sfx'], x_h + 1
        sense = [
            ("Meesho % of Shadowfax volume", f"={sfxc}{mrow}", 0.45, 0.65, "Shadowfax RHP: Meesho ~48-49% of revenue (FY25, H1 FY26); volume share higher (low-yield parcels)"),
            ("Meesho+Flipkart % of Shadowfax", f"={sfxc}{mrow}+{sfxc}{mrow+3}", 0.65, 0.90, "Shadowfax RHP: Meesho + Flipkart ~74.5% of FY25 revenue"),
            ("Valmo % of Meesho", f"={cc['valmo']}{s1}", 0.45, 0.70, "Meesho RHP: Valmo 48.1% of shipped orders FY25, 64.5% H1 FY26 (Apr-Sep'25); benchmark used"),
            ("Ekart % of (Flipkart+Myntra)", f"={L(1)}{b_h+3}", 0.80, 0.90, "Benchmark captive share (Demand_Shipped row 254)"),
            ("ATS % of Amazon", f"={cc['ats']}{s1+6}", 0.85, 0.95, "Benchmark captive share (Demand_Shipped row 255)"),
            ("Max Others-3PL % in any row", f"=MAX({cc['oth']}{s1}:{cc['oth']}{s1+7})", 0.0, 0.30, "No client should leave >30% to unnamed carriers"),
            ("Min Others-3PL % in any row", f"=MIN({cc['oth']}{s1}:{cc['oth']}{s1+7})", -0.0001, 1.0, "Must not be negative"),
        ]
        for i, (lbl, fv, lo, hi, ref) in enumerate(sense):
            r = k_h + 1 + i
            ws.Range(f"{lab}{r}").Value = lbl
            ws.Range(f"{L(1)}{r}").Formula = fv
            ws.Range(f"{L(2)}{r}").Value = lo; ws.Range(f"{L(3)}{r}").Value = hi
            ws.Range(f"{L(4)}{r}").Formula = f'=IF(AND({L(1)}{r}>={L(2)}{r},{L(1)}{r}<={L(3)}{r}),"OK","CHECK")'
            ws.Range(f"{L(5)}{r}").Value = ref
            ws.Range(f"{L(1)}{r}:{L(3)}{r}").NumberFormat = "0.0%"
        st = ws.Range(f"{L(4)}{k_h+1}:{L(4)}{k_h+len(sense)}")
        fc = st.FormatConditions.Add(1, 3, '="CHECK"'); fc.Font.Color = 0x0000C0; fc.Font.Bold = True
        fc = st.FormatConditions.Add(1, 3, '="OK"'); fc.Font.Color = CHK
        if o.get("flags"):
            ws.Range(f"{lab}{k_h+len(sense)+1}").Value = "Why flagged: " + " | ".join(o["flags"])
            ws.Range(f"{lab}{k_h+len(sense)+1}").Font.Italic = True; ws.Range(f"{lab}{k_h+len(sense)+1}").Font.Size = 8
        # source note
        note = ("Delhivery: Expert" if o["dsrc"] == "Expert" else f"Delhivery: {o['dsrc']}") + \
               (" | XB: Expert" if o["xsrc"] == "Expert" else f" | XB: {o['xsrc']}")
        if o["lever"] > 1e-6:
            note += f" | Delhivery Others-ecom trimmed {o['lever']:.2f} Mn (supply > demand)"
        ws.Range(f"{lab}{top-1}").Value = note
        ws.Range(f"{lab}{top-1}").Font.Italic = True; ws.Range(f"{lab}{top-1}").Font.Size = 8
        # widths
        ws.Columns(lab).ColumnWidth = 22
        for k in range(1, 11):
            ws.Columns(L(k)).ColumnWidth = 10.5
        ws.Columns(L(11)).ColumnWidth = 3
    xl.CalculateFull()
    # verification
    bad = []
    for b, m in enumerate(MONTHS):
        c0 = 1 + W * b; L = lambda k: gl(c0 + k)
        r_t, r1 = top + 1, top + 2; r_ck = r1 + 8; s1 = r_ck + 4
        vals = [ws.Range(f"{L(10)}{r}").Value for r in range(r_t, r_t + 9)] + [ws.Range(f"{L(k)}{r_ck}").Value for k in range(1, 11)]
        flags = [ws.Range(f"{L(10)}{r}").Value for r in range(s1, s1 + 8)]
        mins = [ws.Range(f"{L(9)}{r}").Value for r in range(s1, s1 + 8)]
        b_h = s1 + 10
        capd = [round(ws.Range(f"{L(3)}{b_h+1+i}").Value, 3) for i in range(3)]
        mx = max(abs(v or 0) for v in vals)
        print(m, "max|checker|", round(mx, 6), "rows TRUE", all(flags), "min Others share", round(min(mins), 6), "captive diff pp (Valmo, ATS, Ekart/FK+My)", capd)
        if mx > 1e-3 or not all(flags) or min(mins) < -1e-4: bad.append(m)
    ws.Activate(); xl.ActiveWindow.SplitRow = 0
    wb.Save()
    print("saved; problems:", bad)
finally:
    try: wb.Close(SaveChanges=False)
    except Exception: pass
    xl.Quit()
