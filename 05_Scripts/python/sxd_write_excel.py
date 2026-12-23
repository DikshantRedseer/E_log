"""Write Nov'25-Sep'26 Supply x Demand blocks into SupplyXDemand_VF (copy of the data model) via Excel COM,
copying the user's Oct'26 block (CU47:DC69) format and rebuilding formulas."""
import os, sys, json
import win32com.client as win32
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

T = os.environ["TEMP"]
TARGET = sys.argv[1]
P = json.load(open(os.path.join(T, "sxd_plan.json")))
ROWS, plan = P["rows"], P["plan"]
MONTHS = ["Nov'25", "Dec'25", "Jan'26", "Feb'26", "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26", "Sep'26"]
DS = "'Demand_Shipped U 141025'"
DEM_ROW = {"Meesho": 161, "Ajio": 162, "Nykaa Group": 166, "Flipkart": 164, "Myntra": 165, "Amazon": 163}

xl = win32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
xl.ScreenUpdating = False
try:
    wb = xl.Workbooks.Open(TARGET, UpdateLinks=0)
    ws = wb.Worksheets("SupplyXDemand_VF")
    start = ci("DE")
    for b, m in enumerate(MONTHS):
        p = plan[m]
        c0 = start + 10 * b                       # label column
        L = lambda k: gl(c0 + k)                  # 0 label, 1 total, 2 Del, 3 XB, 4 SFX, 5 BD, 6 Cap, 7 Others, 8 checker
        ws.Range("CU47:DC69").Copy(ws.Range(f"{L(0)}47"))
        lab, tot, dl, xb, sf, bd, cp, ot, ck = (L(k) for k in range(9))
        ds, dvf = p["ds_col"], p["dvf_col"]
        # ---- shipments matrix (rows 48-58)
        ws.Range(f"{lab}48").Value = m
        ws.Range(f"{tot}49").Formula = f"={DS}!{ds}172"
        ws.Range(f"{dl}49").Formula = f"=SUM({dl}50:{dl}57)"
        ws.Range(f"{xb}49").Value = round(p["xb_mk"], 6)
        ws.Range(f"{sf}49").Formula = f"={DS}!{ds}240"
        ws.Range(f"{bd}49").Formula = f"={DS}!{ds}242"
        ws.Range(f"{cp}49").Formula = f"=SUM({DS}!{ds}243:{ds}245)"
        ws.Range(f"{ot}49").Formula = f"=SUM({ot}50:{ot}57)"
        ws.Range(f"{ck}49").Formula = f"={tot}49-SUM({dl}49:{ot}49)"
        for i in range(8):
            r, rs = 50 + i, 62 + i
            ws.Range(f"{tot}{r}").Formula = f"={tot}{rs}"
            for col in (dl, xb, sf, bd, cp, ot):
                ws.Range(f"{col}{r}").Formula = f"=${tot}{r}*{col}{rs}"
            ws.Range(f"{ck}{r}").Formula = f"={tot}{r}-SUM({dl}{r}:{ot}{r})"
        for col in (tot, dl, xb, sf, bd, cp, ot, ck):
            ws.Range(f"{col}58").Formula = f"=SUM({col}50:{col}57)-{col}49"
        # ---- share matrix (rows 60-69)
        ws.Range(f"{lab}60").Value = m
        for col in (tot, dl, xb, sf, bd, cp, ot):
            ws.Range(f"{col}61").Formula = f"={col}49"
        ws.Range(f"{ck}61").Formula = f"=SUM({dl}61:{ot}61)-{tot}61"
        f = p["final"]
        for i, name in enumerate(ROWS):
            rs = 62 + i
            if name in DEM_ROW:
                ws.Range(f"{tot}{rs}").Formula = f"={DS}!{ds}{DEM_ROW[name]}"
            elif name == "Shopsy":
                ws.Range(f"{tot}{rs}").Formula = f"='Demand_vF'!{dvf}16"
            else:
                ws.Range(f"{tot}{rs}").Formula = f"={tot}61-SUM({tot}62:{tot}68)"
            d_amt = f["del"][i] * p["dem"][i]
            x_amt = f["xb"][i] * p["dem"][i]
            ws.Range(f"{dl}{rs}").Formula = f"={d_amt:.6f}/{tot}{rs}" if d_amt else "=0"
            ws.Range(f"{xb}{rs}").Formula = f"={x_amt:.6f}/{tot}{rs}" if x_amt else "=0"
            ws.Range(f"{sf}{rs}").Value = round(f["sfx"][i], 8)
            ws.Range(f"{bd}{rs}").Value = round(f["bd"][i], 8)
            ws.Range(f"{cp}{rs}").Value = round(f["cap"][i], 8)
            ws.Range(f"{ot}{rs}").Formula = f"=1-SUM({dl}{rs}:{cp}{rs})"
            ws.Range(f"{ck}{rs}").Formula = f"=ROUND(SUM({dl}{rs}:{ot}{rs}),6)=1"
        # source note above the block
        note = "Delhivery: Expert Marketplace+B2C" if p["dsrc"] == "Expert" else f"Delhivery: {p['dsrc']}"
        note += " | XB: Expert Marketplace+B2C" if p["xsrc"] == "Expert" else f" | XB: {p['xsrc']}"
        if p.get("lever", 0) > 1e-6:
            note += f" | Delhivery Others-ecom trimmed {p['lever']:.2f} Mn (supply > demand)"
        ws.Range(f"{lab}46").Value = note
        ws.Range(f"{lab}46").Font.Italic = True
        ws.Range(f"{lab}46").Font.Size = 8
    xl.CalculateFull()
    # verification read-back
    bad = []
    for b, m in enumerate(MONTHS):
        c0 = start + 10 * b
        ck = gl(c0 + 8)
        vals = [ws.Range(f"{ck}{r}").Value for r in range(49, 58)]
        colck = [ws.Range(f"{gl(c0 + k)}58").Value for k in range(1, 9)]
        rowck = [ws.Range(f"{ck}{r}").Value for r in range(62, 70)]
        negs = [ws.Range(f"{gl(c0 + 7)}{r}").Value for r in range(62, 70)]
        mx = max(abs(v or 0) for v in vals + colck)
        print(m, "max |checker| =", round(mx, 6), "| share rows all TRUE:", all(rowck), "| min Others share:", round(min(negs), 6),
              "| Delhivery total:", round(ws.Range(f"{gl(c0 + 2)}49").Value, 3))
        if mx > 1e-3 or not all(rowck):
            bad.append(m)
    wb.Save()
    print("saved; problems:", bad)
finally:
    try:
        wb.Close(SaveChanges=False)
    except Exception:
        pass
    xl.Quit()
