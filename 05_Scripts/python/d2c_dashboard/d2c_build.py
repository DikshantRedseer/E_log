"""Extend the D2C dashboard DATA with historical months from raw Expert data.
- Jul-Sep'26 rows: kept exactly as in the dashboard (user decision).
- Other months: each raw account -> player learned from Jul-Sep (d2c_map.json), then name / family rules,
  then rule-based for accounts not seen in Jul-Sep (user decision): < 500 forward shipments -> 'Small sellers - Others (Unclassified)',
  else own cleaned name, category Others / Unclassified, no ASP.
- Accounts seen in Jul-Sep that sat in small-seller buckets (unassigned, < 500 over Jul-Sep) are split across that carrier's
  buckets in the Jul-Sep bucket proportions (keeps the category mix; the bucket of each tiny account is not recoverable)."""
import json, re, sys
from collections import defaultdict
sys.path.insert(0, sys.argv[1])
SP = sys.argv[1]
import importlib.util
spec = importlib.util.spec_from_file_location("m", SP + "/d2c_map_rules.py"); M = importlib.util.module_from_spec(spec); spec.loader.exec_module(M)

D = json.load(open(SP + "/dash_data.json"))
RAW = json.load(open(SP + "/d2c_raw.json"))
MAP = json.load(open(SP + "/d2c_map.json"))
P = [list(p) for p in D["players"]]
NAMES = [p[0] for p in P]
idx = {n: i for i, n in enumerate(NAMES)}
CAR = ["Delhivery", "Xpressbees"]
OLD = D["months"]  # Jul-Sep
NEW_MONTHS = ["2025-12", "2026-01", "2026-02", "2026-03", "2026-04", "2026-05", "2026-06", "2026-07", "2026-08", "2026-09", "2026-10"]
mi = {m: i for i, m in enumerate(NEW_MONTHS)}

pkey = defaultdict(list)
for i, n in enumerate(NAMES): pkey[M.alnum(n)].append(i)
fam = [(re.compile(rx, re.I), idx[n]) for n, rx in M.FAMILY.items() if n in idx]
OTHERS_SMALL = idx["Small sellers - Others (Unclassified)"]

def by_name(a):
    for k in M.keys(a):
        c = pkey.get(k, [])
        if len(c) == 1: return c[0]
    for rx, p in fam:
        if rx.search(a): return p
    return None

rows = [[r[0], mi[OLD[r[1]]], r[2], r[3], r[4]] for r in D["rows"]]  # Jul-Sep kept as-is
stats = defaultdict(lambda: defaultdict(int))
new_players = {}
for ci, car in enumerate(CAR):
    months = [m for m in RAW[car] if m not in OLD]
    seen = set().union(*[RAW[car][m].keys() for m in OLD])
    julsep_tot = defaultdict(int)
    for m in OLD:
        for a, x in RAW[car][m].items(): julsep_tot[a] += x[0]
    # Jul-Sep bucket shares for this carrier (by forward shipments)
    bshare = defaultdict(float)
    for r in D["rows"]:
        if r[2] == ci and NAMES[r[0]].startswith("Small sellers"): bshare[r[0]] += r[3]
    bt = sum(bshare.values()); bshare = {p: v / bt for p, v in bshare.items()} if bt else {OTHERS_SMALL: 1.0}
    newtot = defaultdict(int)
    for m in months:
        for a, x in RAW[car][m].items(): newtot[a] += x[0]
    for m in months:
        agg = defaultdict(lambda: [0.0, 0.0])
        for a, x in RAW[car][m].items():
            fwd, rto = x[0], (x[1] if ci == 0 else None)
            if fwd == 0 and not rto: continue
            p = MAP[car].get(a)
            how = "learned from Jul-Sep"
            if p is None:
                p = by_name(a); how = "name / family rule"
            if p is None and a in seen and julsep_tot[a] < 500:
                for bp, sh in bshare.items():
                    g = agg[bp]; g[0] += fwd * sh; g[1] += (rto or 0) * sh
                stats[car]["small-seller buckets (Jul-Sep mix)"] += fwd
                continue
            if p is None:
                if newtot[a] < 500:
                    p = OTHERS_SMALL; how = "new account < 500 -> Small sellers - Others (Unclassified)"
                else:
                    key = M.keys(a)[0]
                    nm = key[:20].capitalize() if key else a
                    if nm in idx: p = idx[nm]
                    else:
                        p = new_players.get(nm)
                        if p is None:
                            P.append([nm, "Others", "Unclassified", None, ""]); NAMES.append(nm)
                            p = len(P) - 1; idx[nm] = p; new_players[nm] = p
                    how = "new account -> own name, Others / Unclassified"
            g = agg[p]; g[0] += fwd; g[1] += (rto or 0)
            stats[car][how] += fwd
        # integer rounding that keeps the month total exact
        raw_tot = sum(x[0] for x in RAW[car][m].values())
        items = sorted(agg.items(), key=lambda kv: -(kv[1][0] % 1))
        ints = {p: [int(v[0]), int(v[1])] for p, v in agg.items()}
        short = raw_tot - sum(v[0] for v in ints.values())
        for p, _ in items[:short]: ints[p][0] += 1
        for p, (f, r_) in ints.items():
            if f or r_: rows.append([p, mi[m], ci, f, r_ if ci == 0 else None])
        assert sum(v[0] for v in ints.values()) == raw_tot, (car, m)

out = {"months": NEW_MONTHS, "carriers": D["carriers"], "players": P, "rows": rows,
       "label": "Delhivery (Dec'25-Oct'26) + Xpressbees (May-Oct'26) forward shipments, raw Expert data"}
json.dump(out, open(SP + "/dash_data_ext.json", "w"), separators=(",", ":"))
tot = defaultdict(int)
for r in rows: tot[(CAR[r[2]], NEW_MONTHS[r[1]])] += r[3]
for k in sorted(tot): print(k, tot[k])
for car, st in stats.items():
    t = sum(st.values()); print(car, {k: f"{v / t:.2%}" for k, v in st.items()})
print("new players added:", len(new_players), "rows:", len(rows), "players:", len(P))
