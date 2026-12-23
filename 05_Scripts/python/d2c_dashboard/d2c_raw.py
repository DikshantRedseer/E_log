"""Load raw Expert data (Delhivery Dec'25-Oct'26, XpressBees May-Oct'26) as forward shipments per account per month.
Delhivery forward = Delivered + RTO (rto = RTO). XpressBees forward = FW raw daily volumes summed (no RTO).
Writes scratchpad/d2c_raw.json: {carrier: {month: {account: [fwd, rto]}}}"""
import json, os, sys
from collections import defaultdict
import pandas as pd, openpyxl

ROOT = sys.argv[1]
OUT = sys.argv[2]
IN = os.path.join(ROOT, "01_Inputs")
D_FILES = {
    "2025-12": "Dec'25/dec.csv.xlsx", "2026-01": "Jan'26/Delhivery_Jan'26.csv.xlsx", "2026-02": "Feb'26/Feb Delhi (1).csv",
    "2026-03": "Mar'26/Mar Delhi_ VF.xlsx", "2026-04": "Apr'26/data (45).csv", "2026-05": "May'26/may 26.csv",
    "2026-06": "June'26/Jun Delhi 2026.csv", "2026-07": "July'26/Delhivery July'26.csv", "2026-08": "Aug'26/Delhi Aug 2026.csv",
    "2026-09": "Sep'26/DelhiV Sep 2026.csv", "2026-10": "Oct'26/DelhiV Oct 2026_.csv",
}
out = {"Delhivery": {}, "Xpressbees": {}}
for m, f in D_FILES.items():
    p = os.path.join(IN, "Delhivery", "Raw Expert Data", f)
    df = pd.read_csv(p, low_memory=False) if p.endswith(".csv") else pd.read_excel(p)
    df = df[df["cl"].notna()]
    for c in ("Delivered", "RTO"):
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    acc = defaultdict(lambda: [0, 0, ""])
    for cl, cat, dv, rto in zip(df["cl"].astype(str), df["cl_cat"].astype(str), df["Delivered"], df["RTO"]):
        a = acc[cl]; a[0] += int(dv + rto); a[1] += int(rto); a[2] = a[2] or cat
    out["Delhivery"][m] = dict(acc)
    print("Delhivery", m, len(acc), sum(v[0] for v in acc.values()), flush=True)

X_SHEETS = {"2026-05": "May - FW Raw Data", "2026-06": "June - FW Raw Data", "2026-07": "July - FW Raw Data",
            "2026-08": "August - FW Raw Data", "2026-09": "September - FW Raw Data", "2026-10": "October - FW Raw Data"}
wb = openpyxl.load_workbook(os.path.join(IN, "XpressBees", "XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx"), read_only=True, data_only=True)
for m, sh in X_SHEETS.items():
    ws = wb[sh]
    acc = defaultdict(lambda: [0, None])
    rows = list(ws.iter_rows(values_only=True))
    head = rows[0]
    day_cols = [j for j, v in enumerate(head) if v is not None and hasattr(v, "year")]  # each day: name col j, volume col j+1
    for row in rows[1:]:
        for j in day_cols:
            if j + 1 >= len(row): continue
            name, vol = row[j], row[j + 1]
            if name is None or vol is None or not isinstance(vol, (int, float)): continue
            if str(name).strip().lower() == "grand total": continue
            acc[str(name).strip()][0] += int(vol)
    out["Xpressbees"][m] = {k: [v[0], None] for k, v in acc.items()}
    print("Xpressbees", m, len(acc), sum(v[0] for v in acc.values()), flush=True)
json.dump(out, open(OUT, "w"))
