"""Learn raw account -> dashboard player mapping from Jul-Sep'26 (where both exist), validated by exact sums.
Writes d2c_map.json {carrier: {account: playerIdx}} and prints coverage."""
import json, re, sys, itertools
from collections import defaultdict

SP = sys.argv[1]
D = json.load(open(SP + "/dash_data.json"))
RAW = json.load(open(SP + "/d2c_raw.json"))
for c in RAW.values():
    for m in c.values():
        m.pop("Grand Total", None)
P = D["players"]; NAMES = [p[0] for p in P]
CAR = ["Delhivery", "Xpressbees"]
MONTHS = D["months"]  # 2026-07..09

def alnum(s): return re.sub(r"[^a-z0-9]", "", s.lower())

STRIP = r"\b(SURFACE|EXPRESS|B2C|C2C|B2B|FRANCHISE|SMALL|HEAVY|AIR|LARGE|E2E|SB|CONSOL|REVERSE|RVP|WH|FWD|PVT|LTD|PRIVATE|LIMITED|QC|COD|PREPAID|NEW)\b"
def keys(acc):
    """candidate normalised keys for an account name"""
    a = acc.strip()
    m = re.match(r"^[0-9a-f]{6}-(.*)-do$", a, re.I)
    ks = []
    if m:
        core = m.group(1); ks.append(alnum(core)[:20]); ks.append(alnum(core))
    b = re.sub(STRIP, " ", a, flags=re.I)
    b = re.sub(r"\b\d+[A-Z]*\b", " ", b)
    ks += [alnum(b), alnum(a)]
    return [k for k in dict.fromkeys(ks) if k]

FAMILY = {
    "Shiprocket": r"^SRMSP|SHIPROCKET|BIGFOOT RETAIL|^SR BFSI|^SR ", "Axis Bank": r"AXIS(BANK|DEBIT|WELCOME|CB)|^Axis (Debit|Welcome|Credit)",
    "Herbalife": r"HERBALIFE", "HealthKart": r"HEALTHKART", "SBI Card": r"^SBI\b|SBI CARD", "H&M": r"^HANDM|H&M",
    "Velocity": r"VELOCITY", "Tata 1mg": r"1MG", "Pilgrim": r"PILGRIM", "Exyte Solutions": r"EXYTE", "The Souled Store": r"SOULED",
    "boAt (Imagine Marketing)": r"\bBOAT\b|IMAGINE ?MARKETING", "Plum": r"PLUM", "Ayurveda (various)": r"AYURVED", "Herbal (various)": r"HERBAL(?!IFE)",
    "Onestop": r"ONESTO", "Quickship": r"QUICKSHIP", "Atiya Herbs": r"ATIYA", "Uniqlo": r"UNIQLO", "Vijaya": r"^VIJAYA", "Hopscotch": r"HOPSCOTCH",
    "Delta Brands": r"^DELTA", "Gautam": r"^GAUTAM", "Akexpress": r"^AK ?EXPRESS", "Galaxy Enterprises": r"GALAXY", "Healthunbox250dry": r"HEALTHUNBOX",
}

def mitm(cands, target, AV):
    """exact subset sum on vectors (meet in the middle)"""
    h = len(cands) // 2
    L, R = cands[:h], cands[h:]
    def sums(xs):
        out = {}
        for n in range(len(xs) + 1):
            for sub in itertools.combinations(xs, n):
                v = tuple(map(sum, zip(*[AV[a] for a in sub]))) if sub else tuple([0] * len(target))
                out.setdefault(v, sub)
        return out
    SL = sums(L)
    for n in range(len(R) + 1):
        for sub in itertools.combinations(R, n):
            v = tuple(map(sum, zip(*[AV[a] for a in sub]))) if sub else tuple([0] * len(target))
            need = tuple(t - x for t, x in zip(target, v))
            if need in SL:
                return list(SL[need]) + list(sub)
    return None

pkey = defaultdict(list)
for i, n in enumerate(NAMES):
    pkey[alnum(n)].append(i)

def run(cidx):
    car = CAR[cidx]
    nd = 6 if cidx == 0 else 3
    def vec_raw(acc):
        v = []
        for m in MONTHS:
            x = RAW[car][m].get(acc)
            v.append(x[0] if x else 0)
            if nd == 6: v.append(x[1] if x else 0)
        return tuple(v)
    accs = sorted(set().union(*[RAW[car][m].keys() for m in MONTHS]))
    AV = {a: vec_raw(a) for a in accs}
    PV = defaultdict(lambda: [0] * nd)
    for r in D["rows"]:
        if r[2] != cidx: continue
        k = r[1] * (2 if nd == 6 else 1)
        PV[r[0]][k] += r[3]
        if nd == 6: PV[r[0]][k + 1] += r[4] or 0
    PV = {p: tuple(v) for p, v in PV.items()}
    resid = dict(PV)  # player -> remaining vector
    assign = {}
    def take(a, p):
        assign[a] = p
        resid[p] = tuple(x - y for x, y in zip(resid[p], AV[a]))
    # pass 1: name key equals a player name -> assign if it does not overshoot
    for a in accs:
        for k in keys(a):
            cands = [p for p in pkey.get(k, []) if p in resid]
            if len(cands) == 1:
                p = cands[0]
                if all(r >= x for r, x in zip(resid[p], AV[a])):
                    take(a, p)
                break
    # pass 2: exact vector equal to a player's remaining vector (unique, non-trivial)
    byvec = defaultdict(list)
    for p, v in resid.items():
        if any(v): byvec[v].append(p)
    for a in accs:
        if a in assign: continue
        v = AV[a]
        if sum(v) >= 30 and len(byvec.get(v, [])) == 1:
            p = byvec[v][0]
            if resid[p] == v:
                take(a, p); byvec[v] = []
    # pass 2b: client-group (cl_cat) families: all still-unassigned accounts of one cl_cat sum to a player's remainder
    catof = {}
    for m in MONTHS:
        for a, x in RAW[car][m].items():
            if len(x) > 2 and x[2] and x[2].lower() not in ("others", "nan", ""): catof.setdefault(a, x[2])
    fam = defaultdict(list)
    for a, c in catof.items():
        if a not in assign: fam[c].append(a)
    for c, members in fam.items():
        tot = tuple(map(sum, zip(*[AV[a] for a in members])))
        hits = [p for p, v in resid.items() if v == tot and any(v)]
        if len(hits) == 1:
            for a in members: take(a, hits[0])
        else:
            # family covers part of a player: assign if every member fits a single named player containing that cat key
            ck = alnum(c)
            ps = [p for p in resid if any(resid[p]) and (alnum(NAMES[p]).startswith(ck[:5]) or ck.startswith(alnum(NAMES[p])[:5]))]
            if len(ps) == 1 and all(r >= x for r, x in zip(resid[ps[0]], tot)):
                for a in members: take(a, ps[0])
    # pass 3: prefix families: players still short, accounts whose key starts with player's key (or vice versa)
    for p, v in sorted(resid.items(), key=lambda x: -sum(x[1])):
        if not any(v) or NAMES[p].startswith("Small sellers"): continue
        pk = alnum(NAMES[p])
        if len(pk) < 3: continue
        cands = [a for a in accs if a not in assign and any(k.startswith(pk[:max(4, min(len(pk), 6))]) for k in keys(a))]
        cands = [a for a in cands if all(r >= x for r, x in zip(resid[p], AV[a]))]
        tot = tuple(map(sum, zip(*[AV[a] for a in cands]))) if cands else None
        if cands and tot == resid[p]:
            for a in cands: take(a, p)
        elif cands and len(cands) <= 34:
            hit = mitm(cands, resid[p], AV)
            if hit:
                for a in hit: take(a, p)
    # pass 4: named families (aliases seen in the raw names), assign every family member that fits the remainder
    for p, v in sorted(resid.items(), key=lambda x: -sum(x[1])):
        if not any(v): continue
        rx = FAMILY.get(NAMES[p])
        if not rx: continue
        cands = sorted([a for a in accs if a not in assign and re.search(rx, a, re.I)], key=lambda a: -sum(AV[a]))
        hit = mitm(cands, resid[p], AV) if len(cands) <= 30 else None
        if hit:
            for a in hit: take(a, p)
            continue
        for a in cands:  # greedy: largest first while it fits
            if all(r >= x for r, x in zip(resid[p], AV[a])): take(a, p)
    done = {p for p, v in resid.items() if not any(v)}
    tot_all = sum(sum(v[::2] if nd == 6 else v) for v in PV.values())
    ok_vol = sum(sum(PV[p][::2] if nd == 6 else PV[p]) for p in done)
    small = [p for p in PV if NAMES[p].startswith("Small sellers")]
    small_vol = sum(sum(PV[p][::2] if nd == 6 else PV[p]) for p in small)
    rawvol = sum(sum(AV[a][::2] if nd == 6 else AV[a]) for a in accs)
    asg = sum(sum(AV[a][::2] if nd == 6 else AV[a]) for a in assign)
    print(f"{car}: raw volume assigned to a player {asg / rawvol:.2%}")
    print(f"{car}: players {len(PV)}, fully matched {len(done)} ({ok_vol / tot_all:.1%} of volume); small-seller buckets {small_vol / tot_all:.2%}; accounts {len(accs)}, assigned {len(assign)}")
    left = sorted(((p, v) for p, v in resid.items() if any(v) and not NAMES[p].startswith("Small sellers")), key=lambda x: -sum(x[1]))
    print("  biggest unmatched players:", [(NAMES[p], sum(v[::2] if nd == 6 else v)) for p, v in left[:25]])
    return assign, resid, AV, PV

res = {}
for c in (0, 1):
    a, r, av, pv = run(c)
    res[CAR[c]] = a
json.dump(res, open(SP + "/d2c_map.json", "w"))
