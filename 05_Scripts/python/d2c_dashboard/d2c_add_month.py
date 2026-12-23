"""Add one new month (both carriers) to the D2C dashboard data, with the same account -> player rules as d2c_build.py.
  Delhivery raw CSV/XLSX (cl, Delivered, RTO): forward = Delivered + RTO.  Xpressbees monthly file, sheet FWD (daily name/volume pairs).
Rules per account: mapped before (any month Dec'25-Oct'26) -> same player; else name key / family alias; else seen in Jul-Sep with
< 500 -> small-seller buckets in the carrier's Jul-Sep mix; else < 500 this month -> Small sellers - Others (Unclassified);
else own cleaned name (Others / Unclassified).
Usage: python d2c_add_month.py <work folder> <month YYYY-MM> <delhivery file or -> <xpressbees file or -> <in data json> <out data json>"""
import json, re, sys, importlib.util
from collections import defaultdict
import pandas as pd, openpyxl

SP, MONTH, DFILE, XFILE, IN_JSON, OUT_JSON = sys.argv[1:7]
spec = importlib.util.spec_from_file_location("m", SP + "/d2c_map_rules.py"); M = importlib.util.module_from_spec(spec); spec.loader.exec_module(M)
D0 = json.load(open(SP + "/dash_data.json"))          # original Jul-Sep dashboard (for learned mapping + bucket mix)
RAW = json.load(open(SP + "/d2c_raw.json"))
MAP = json.load(open(SP + "/d2c_map.json"))
DATA = json.load(open(IN_JSON))                       # current extended data (Dec'25-Oct'26)
assert MONTH not in DATA["months"], f"{MONTH} already in the data"
CAR = ["Delhivery", "Xpressbees"]
NAMES0 = [p[0] for p in D0["players"]]
OLD = D0["months"]
OTHERS_SMALL = "Small sellers - Others (Unclassified)"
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

def read_delhivery(f):
    df = pd.read_csv(f, low_memory=False) if f.lower().endswith(".csv") else pd.read_excel(f)
    df = df[df["cl"].notna()]
    acc = defaultdict(lambda: [0, 0])
    for cl, dv, rto in zip(df["cl"].astype(str), pd.to_numeric(df["Delivered"], errors="coerce").fillna(0), pd.to_numeric(df["RTO"], errors="coerce").fillna(0)):
        acc[cl][0] += int(dv + rto); acc[cl][1] += int(rto)
    return acc

def read_xb(f):
    wb = openpyxl.load_workbook(f, read_only=True, data_only=True)
    ws = next(w for w in wb.worksheets if w.title.strip().upper() in ("FWD", "FW"))
    rows = list(ws.iter_rows(values_only=True))
    days = [j for j, v in enumerate(rows[0]) if v is not None and hasattr(v, "year")]
    acc = defaultdict(lambda: [0, None])
    for row in rows[1:]:
        for j in days:
            if j + 1 >= len(row): continue
            name, vol = row[j], row[j + 1]
            if name is None or not isinstance(vol, (int, float)): continue
            if str(name).strip().lower() == "grand total": continue
            acc[str(name).strip()][0] += int(vol)
    return acc

DATA["months"].append(MONTH)
mi = len(DATA["months"]) - 1
idx = {p[0]: i for i, p in enumerate(DATA["players"])}
report = {}
for ci, (car, f) in enumerate(zip(CAR, [DFILE, XFILE])):
    if f == "-": continue
    acc = read_delhivery(f) if ci == 0 else read_xb(f)
    raw = RAW[car]
    seen = set().union(*[raw[m].keys() for m in OLD if m in raw])
    julsep = defaultdict(int)
    for m in OLD:
        for a, x in raw.get(m, {}).items(): julsep[a] += x[0]
    hist = defaultdict(int)  # non Jul-Sep history, as in d2c_build.py
    for m, accs in raw.items():
        if m in OLD: continue
        for a, x in accs.items(): hist[a] += x[0]
    mix = defaultdict(float)
    for r in D0["rows"]:
        if r[2] == ci and NAMES0[r[0]].startswith("Small sellers"): mix[NAMES0[r[0]]] += r[3]
    t = sum(mix.values()); mix = {k: v / t for k, v in mix.items()} if t else {OTHERS_SMALL: 1.0}
    agg = defaultdict(lambda: [0.0, 0.0]); how = defaultdict(int)
    for a, (fwd, rto) in acc.items():
        if fwd == 0 and not rto: continue
        p = NAMES0[MAP[car][a]] if a in MAP[car] else None; h = "learned from Jul-Sep"
        if p is None: p = by_name(a); h = "name / family rule"
        if p is None and a in seen and julsep[a] < 500:
            for bp, sh in mix.items(): g = agg[bp]; g[0] += fwd * sh; g[1] += (rto or 0) * sh
            how["small-seller buckets (Jul-Sep mix)"] += fwd; continue
        if p is None:
            if hist[a] + fwd < 500: p = OTHERS_SMALL; h = "< 500 -> Small sellers - Others"
            else:
                k = M.keys(a)[0]; p = k[:20].capitalize() if k else a; h = "own name, Others / Unclassified"
        g = agg[p]; g[0] += fwd; g[1] += rto or 0; how[h] += fwd
    total = sum(x[0] for x in acc.values())
    ints = {p: [int(v[0]), int(v[1])] for p, v in agg.items()}
    short = total - sum(v[0] for v in ints.values())
    for p, _ in sorted(agg.items(), key=lambda kv: -(kv[1][0] % 1))[:short]: ints[p][0] += 1
    new = 0
    for p, (fw, rt) in ints.items():
        if not (fw or rt): continue
        if p not in idx:
            DATA["players"].append([p, "Others", "Unclassified", None, ""]); idx[p] = len(DATA["players"]) - 1; new += 1
        DATA["rows"].append([idx[p], mi, ci, fw, rt if ci == 0 else None])
    assert sum(v[0] for v in ints.values()) == total
    report[car] = {"forward": total, "accounts": len(acc), "new players": new, **{k: f"{v / total:.2%}" for k, v in how.items()}}
json.dump(DATA, open(OUT_JSON, "w"), separators=(",", ":"))
print(json.dumps(report, indent=1))
