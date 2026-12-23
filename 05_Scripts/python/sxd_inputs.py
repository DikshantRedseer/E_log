"""Collect Expert inputs for the Supply x Demand matrix, Nov'25-Oct'26:
Delhivery named clients (by cl_cat, as in the user's Oct'26 block), Delhivery / XpressBees Marketplace+B2C totals,
XpressBees named clients."""
import os, json
from collections import defaultdict
import openpyxl
import pandas as pd

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # 05_Scripts/python -> root
BM = os.path.join(os.environ["TEMP"], "client_analysis_bm.xlsx")
EXPERT = os.path.join(ROOT, "01_Inputs", "Delhivery", "Raw Expert Data")
FILES = {"Dec'25": "Dec'25/dec.csv.xlsx", "Jan'26": "Jan'26/Delhivery_Jan'26.csv.xlsx", "Feb'26": "Feb'26/Feb Delhi (1).csv",
         "Mar'26": "Mar'26/Mar Delhi_ VF.xlsx", "Apr'26": "Apr'26/data (45).csv", "May'26": "May'26/may 26.csv",
         "Jun'26": "June'26/Jun Delhi 2026.csv", "Jul'26": "July'26/Delhivery July'26.csv", "Aug'26": "Aug'26/Delhi Aug 2026.csv",
         "Sep'26": "Sep'26/DelhiV Sep 2026.csv", "Oct'26": "Oct'26/DelhiV Oct 2026_.csv"}
CATMAP = {"FTPL": "Meesho", "Ajio": "Ajio", "Nykaa": "Nykaa Group", "Flipkart": "Flipkart", "Myntra": "Myntra", "Amazon": "Amazon"}

out = {"del_named": {}, "del_mkb2c": {}, "xb_named": {}, "xb_mkb2c": {}, "del_total": {}, "xb_total": {}}
for m, f in FILES.items():
    p = os.path.join(EXPERT, f)
    df = pd.read_csv(p) if p.endswith(".csv") else pd.read_excel(p)
    df = df[df["cl"].notna()]
    df["Total"] = pd.to_numeric(df["Total"], errors="coerce").fillna(0)
    g = df.groupby("cl_cat")["Total"].sum() / 1e6
    out["del_named"][m] = {v: float(g.get(k, 0.0)) for k, v in CATMAP.items()}
    out["del_named"][m]["Shopsy"] = 0.0

# Marketplace + B2C totals and XB named clients from the business-model workbook (Monthly Client Analysis)
XB_NAMED = {"Meesho": "Meesho", "AJIO": "Ajio", "Nykaa": "Nykaa Group", "Nykaa Fashion": "Nykaa Group", "Nykaa BPC": "Nykaa Group",
            "Flipkart": "Flipkart", "Myntra": "Myntra", "Amazon": "Amazon", "Shopsy": "Shopsy"}
wb = openpyxl.load_workbook(BM, read_only=True, data_only=True)
ws = wb["Monthly Client Analysis"]
d_mk = defaultdict(float); x_mk = defaultdict(float); x_named = defaultdict(lambda: defaultdict(float))
d_tot = defaultdict(float); x_tot = defaultdict(float); xb_names = defaultdict(float)
for i, row in enumerate(ws.iter_rows(min_row=4, values_only=True)):
    if i == 0:
        h = row
        iF, iG = h.index("Observed Delhivery Shipments (Lakh)"), h.index("Observed XpressBees Shipments (Lakh)")
        iB = [j for j, x in enumerate(h) if x and str(x).startswith("Business Model (")][0]
        iName = h.index("Client Name")
        continue
    m = row[0]
    if not m:
        continue
    dv, xv = (row[iF] or 0) / 10, (row[iG] or 0) / 10  # lakh -> Mn
    d_tot[m] += dv; x_tot[m] += xv
    if row[iB] in ("Marketplace", "B2C"):
        d_mk[m] += dv; x_mk[m] += xv
    nm = row[iName]
    if nm in XB_NAMED and xv:
        x_named[m][XB_NAMED[nm]] += xv
    if xv and m == "Oct'26" and any(k in str(nm).lower() for k in ("nykaa", "shopsy", "myntra", "amazon", "flipkart")):
        xb_names[nm] += xv
out["del_mkb2c"] = dict(d_mk); out["xb_mkb2c"] = dict(x_mk)
out["del_total"] = dict(d_tot); out["xb_total"] = dict(x_tot)
out["xb_named"] = {m: dict(v) for m, v in x_named.items()}
print("XB Oct named-ish raw:", dict(xb_names))
json.dump(out, open(os.path.join(os.environ["TEMP"], "sxd_inputs.json"), "w"), indent=1)
for m in FILES:
    print(m, "Del named", {k: round(v, 3) for k, v in out["del_named"][m].items()}, "Del Mk+B2C", round(out["del_mkb2c"].get(m, 0), 3),
          "| XB named", {k: round(v, 3) for k, v in out["xb_named"].get(m, {}).items()}, "XB Mk+B2C", round(out["xb_mkb2c"].get(m, 0), 3))
