"""Add a client-type split (B2C e-commerce / B2B / Franchise-C2C / Logistics-3PL / BFSI) to the D2C dashboard data.
Client type comes from each raw account's name (and Delhivery cl_cat), with the same rules as the portal's Supply x Demand
page (src/lib/sxd/classify.ts) plus accounts tagged "B2B" in their name. Each player-month-carrier row is split in proportion
to the client types of the accounts mapped to that player in that month (same mapping rules as d2c_build.py / d2c_add_month.py),
so every row total is unchanged. Row format becomes [player, month, carrier, fwd, rto, clientTypeIdx]; DATA.segments lists the types.
Usage: python d2c_segments.py <work folder> <in data json> <out data json> <delhivery Nov file> <xpressbees Nov file>"""
import json, re, sys, importlib.util
from collections import defaultdict
import pandas as pd, openpyxl

SP, IN_JSON, OUT_JSON, DNOV, XNOV = sys.argv[1:6]
spec = importlib.util.spec_from_file_location("m", SP + "/d2c_map_rules.py"); M = importlib.util.module_from_spec(spec); spec.loader.exec_module(M)
D0 = json.load(open(SP + "/dash_data.json")); RAW = json.load(open(SP + "/d2c_raw.json")); MAP = json.load(open(SP + "/d2c_map.json"))
DATA = json.load(open(IN_JSON))
SEGS = ["B2C e-commerce", "B2B", "Franchise / C2C", "Logistics / 3PL", "BFSI"]

NON_ECOM_CL_CAT = {"BFSI", "SHIPROCKET", "KARTROCKET", "NIMBUS", "FEDEX", "SHIPSTREAK"}
BFSI = re.compile(r"BANK|SBI ?CARD|\bCRED\b|PHONEPE|PAYTM(?! ?MALL)|BHARATPE|FINSERV|FINANC|INSURANCE|ONGRID|PINELABS|AUSMALL|MAILROOM|WELCOME")
LOG = re.compile(r"SHIPROCKET|SHIPROKET|KART ?ROCKET|NIMBUS|ITHINK|SHIPWAY|SHIPFAST|SHIPMOZO|SELLOSHIP|RAPIDSHYP|^VELOCITY|^GOEX|^TENSOR|EFLOGISTIC|^PROZO|WAREIQ|ESHOPBOX|SHIPDELIGHT|SHIPCLUES|BIGSHIP|SHIPEASO|DELHIVERY DIRECT|^FEDEX|ARAMEX|^DHL|BLUEDART|ECOM ?EXPRESS|LOGISTIC|COURIER|CARGO|SUPPLY ?CHAIN|^FYND|XPRESSBEES WALLET|BIGFOOT RETAIL")
FR = re.compile(r"FRANCHIS|\bC2C\b|COURIER")
B2B = re.compile(r"SUPERSTORE BY NYKAA|^UDAAN|MOGLIX|INDUSTRYBUYING|JUMBOTAIL|OFBUSINESS|BIJNIS|KIRANA ?CLUB|WHOLESALE|DISTRIBUTOR|\bB2B\b")
def seg(name, cat=""):
    c = re.sub(r"[^A-Z]", "", str(cat or "").upper()); n = re.sub(r"^[0-9A-F]{6}-", "", str(name or "").upper().strip())
    if c == "BFSI" or BFSI.search(n): return 4
    if c in NON_ECOM_CL_CAT or LOG.search(n): return 3
    if FR.search(n): return 2
    if B2B.search(n): return 1
    return 0

# November raw (not in d2c_raw.json)
df = pd.read_csv(DNOV, low_memory=False) if DNOV.lower().endswith(".csv") else pd.read_excel(DNOV)
df = df[df["cl"].notna()]; nov_d = defaultdict(lambda: [0, 0, ""])
for cl, cat, dv, rto in zip(df["cl"].astype(str), df["cl_cat"].astype(str), pd.to_numeric(df["Delivered"], errors="coerce").fillna(0), pd.to_numeric(df["RTO"], errors="coerce").fillna(0)):
    a = nov_d[cl]; a[0] += int(dv + rto); a[1] += int(rto); a[2] = a[2] or cat
wb = openpyxl.load_workbook(XNOV, read_only=True, data_only=True); ws = next(w for w in wb.worksheets if w.title.strip().upper() in ("FWD", "FW"))
rows = list(ws.iter_rows(values_only=True)); days = [j for j, v in enumerate(rows[0]) if v is not None and hasattr(v, "year")]; nov_x = defaultdict(lambda: [0, None])
for row in rows[1:]:
    for j in days:
        if j + 1 < len(row) and row[j] is not None and isinstance(row[j + 1], (int, float)) and str(row[j]).strip().lower() != "grand total":
            nov_x[str(row[j]).strip()][0] += int(row[j + 1])
RAW["Delhivery"]["2026-11"] = dict(nov_d); RAW["Xpressbees"]["2026-11"] = dict(nov_x)

NAMES0 = [p[0] for p in D0["players"]]; OLD = D0["months"]; OTHERS_SMALL = "Small sellers - Others (Unclassified)"
pkey = defaultdict(list)
for n in NAMES0: pkey[M.alnum(n)].append(n)
fam = [(re.compile(rx, re.I), n) for n, rx in M.FAMILY.items() if n in set(NAMES0)]
def by_name(a):
    for k in M.keys(a):
        c = pkey.get(k, [])
        if len(c) == 1: return c[0]
    for rx, n in fam:
        if rx.search(a): return n
    return None

# segVol[carrier][month][player] = [vol per segment]
segvol = {}
for ci, car in enumerate(["Delhivery", "Xpressbees"]):
    raw = RAW[car]; seen = set().union(*[raw[m].keys() for m in OLD if m in raw])
    julsep = defaultdict(int)
    for m in OLD:
        for a, x in raw.get(m, {}).items(): julsep[a] += x[0]
    hist = defaultdict(int)  # Dec'25-Oct'26 outside Jul-Sep (d2c_build "newtot")
    for m, accs in raw.items():
        if m in OLD or m == "2026-11": continue
        for a, x in accs.items(): hist[a] += x[0]
    mix = defaultdict(float)
    for r in D0["rows"]:
        if r[2] == ci and NAMES0[r[0]].startswith("Small sellers"): mix[NAMES0[r[0]]] += r[3]
    t = sum(mix.values()); mix = {k: v / t for k, v in mix.items()} if t else {OTHERS_SMALL: 1.0}
    segvol[ci] = {}
    for m, accs in raw.items():
        sv = defaultdict(lambda: [0.0] * len(SEGS))
        for a, x in accs.items():
            fwd = x[0]
            if not fwd: continue
            s = seg(a, x[2] if len(x) > 2 else "")
            p = NAMES0[MAP[car][a]] if a in MAP[car] else by_name(a)
            if p is None and a in seen and julsep[a] < 500:
                for bp, sh in mix.items(): sv[bp][s] += fwd * sh
                continue
            if p is None:
                small = (hist[a] + fwd < 500) if m == "2026-11" else (hist[a] < 500)
                if small: p = OTHERS_SMALL
                else:
                    k = M.keys(a)[0]; p = k[:20].capitalize() if k else a
            sv[p][s] += fwd
        segvol[ci][m] = sv

def split(total, shares):
    if total is None: return [None] * len(shares)
    raw = [total * s for s in shares]; ints = [int(x) for x in raw]; short = int(total) - sum(ints)
    for i in sorted(range(len(raw)), key=lambda i: -(raw[i] % 1))[:short]: ints[i] += 1
    return ints

out_rows = []; nos = 0; tot = defaultdict(float)
for p, mi, ci, fwd, rto in [r[:5] for r in DATA["rows"]]:
    name = DATA["players"][p][0]; m = DATA["months"][mi]
    v = segvol.get(ci, {}).get(m, {}).get(name)
    if not v or not sum(v): v = [1.0] + [0.0] * (len(SEGS) - 1); nos += fwd
    sh = [x / sum(v) for x in v]
    fs, rs = split(fwd, sh), split(rto, sh)
    for si in range(len(SEGS)):
        if fs[si] or (rs[si] or 0): out_rows.append([p, mi, ci, fs[si], rs[si], si]); tot[(ci, si)] += fs[si]
assert sum(r[3] for r in out_rows) == sum(r[3] for r in DATA["rows"])
DATA["rows"] = out_rows; DATA["segments"] = SEGS
json.dump(DATA, open(OUT_JSON, "w"), separators=(",", ":"))
allv = sum(tot.values())
for ci in (0, 1):
    c = sum(v for (k, s), v in tot.items() if k == ci)
    print(["Delhivery", "Xpressbees"][ci], {SEGS[s]: f"{tot[(ci, s)] / c:.2%}" for s in range(len(SEGS))})
print("rows", len(out_rows), "volume with no account detail (kept as B2C):", f"{nos / allv:.2%}")
