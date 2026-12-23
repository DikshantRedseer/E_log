"""Write public/d2c/account_map.json: what the portal needs to add a new Delhivery month (e.g. Nov'26) to the D2C dashboard
from an uploaded raw Expert file, using the same rules as d2c_build.py.
  known   : every Delhivery account seen Dec'25-Oct'26 -> player name, or "__mix__" (small-seller buckets in the Jul-Sep mix)
  players : dashboard player names (for name-key matching of accounts never seen before)
  family  : alias regexes per player
  mix     : Delhivery small-seller bucket shares (Jul-Sep)
Usage: python d2c_portal_map.py <work folder with dash_data.json, d2c_raw.json, d2c_map.json, d2c_map_rules.py> <out json>"""
import json, re, sys, importlib.util
from collections import defaultdict

SP, OUT = sys.argv[1], sys.argv[2]
spec = importlib.util.spec_from_file_location("m", SP + "/d2c_map_rules.py"); M = importlib.util.module_from_spec(spec); spec.loader.exec_module(M)
D = json.load(open(SP + "/dash_data.json"))
RAW = json.load(open(SP + "/d2c_raw.json"))["Delhivery"]
MAP = json.load(open(SP + "/d2c_map.json"))["Delhivery"]
NAMES = [p[0] for p in D["players"]]
idx = {n: i for i, n in enumerate(NAMES)}
OLD = D["months"]
OTHERS_SMALL = "Small sellers - Others (Unclassified)"

pkey = defaultdict(list)
for i, n in enumerate(NAMES): pkey[M.alnum(n)].append(i)
fam = [(re.compile(rx, re.I), n) for n, rx in M.FAMILY.items() if n in idx]

def by_name(a):
    for k in M.keys(a):
        c = pkey.get(k, [])
        if len(c) == 1: return NAMES[c[0]]
    for rx, n in fam:
        if rx.search(a): return n
    return None

seen = set().union(*[RAW[m].keys() for m in OLD])
julsep = defaultdict(int)
for m in OLD:
    for a, x in RAW[m].items(): julsep[a] += x[0]
newtot = defaultdict(int)
for m in RAW:
    if m in OLD: continue
    for a, x in RAW[m].items(): newtot[a] += x[0]

known = {}
for m in RAW:
    for a in RAW[m]:
        if a in known: continue
        p = NAMES[MAP[a]] if a in MAP else by_name(a)
        if p is None and a in seen and julsep[a] < 500: p = "__mix__"
        if p is None:
            if newtot[a] < 500: p = OTHERS_SMALL
            else:
                key = M.keys(a)[0]
                p = key[:20].capitalize() if key else a
        known[a] = p

mix = defaultdict(float)
for r in D["rows"]:
    if r[2] == 0 and NAMES[r[0]].startswith("Small sellers"): mix[NAMES[r[0]]] += r[3]
t = sum(mix.values()); mix = {k: v / t for k, v in mix.items()}

out = {"known": known, "players": NAMES, "family": {n: rx for n, rx in M.FAMILY.items() if n in idx},
       "mix": mix, "othersSmall": OTHERS_SMALL, "threshold": 500,
       "note": "Built by 05_Scripts/python/d2c_dashboard/d2c_portal_map.py from Dec'25-Oct'26 raw Expert data"}
json.dump(out, open(OUT, "w"), separators=(",", ":"))
print("accounts", len(known), "players", len(NAMES), "mix buckets", len(mix))
