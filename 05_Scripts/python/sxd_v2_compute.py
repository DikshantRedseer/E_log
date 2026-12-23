"""Improved Supply x Demand 2x2 (v2): captive split into Valmo / Ekart / ATS tied to benchmark totals;
Delhivery / XpressBees from Expert (Marketplace + B2C); Shadowfax / BlueDart are the only flexible columns."""
import os, json

T = os.environ["TEMP"]
P = json.load(open(os.path.join(T, "sxd_plan.json")))   # demand, supply totals, Expert inputs per month (v1)
ROWS, plan = P["rows"], P["plan"]
MI, AJ, NY, FK, SH, MY, AM, OT = range(8)
# seeds = user's Oct'26 shares
SEED_SFX = [0.2092, 0.02, 0.0196, 0.06, 0.01, 0.0217, 0.0275, 0.0961]
SEED_BD = [0, 0.0212, 0.0376, 0.0434, 0.01, 0.0556, 0.0698, 0.0795]
SEED_EK = {FK: 0.843, SH: 0.86, MY: 0.7912}
DEL_OTH_CAP = 0.6507

import openpyxl
from openpyxl.utils import column_index_from_string as ci
ds = openpyxl.load_workbook(os.path.join(T, "dm.xlsx"), data_only=True, read_only=True)["Demand_Shipped U 141025"]
DSR = {r: list(x) for r, x in zip(range(1, 260), ds.iter_rows(min_row=1, max_row=259, values_only=True))}
v = lambda r, col: float(DSR[r][ci(col) - 1] or 0)

out = {}
for m, p in plan.items():
    D = p["dem"]; n = 8; col = p["ds_col"]
    valmo, ekart, ats = v(244, col), v(245, col), v(243, col)
    sfx_t, bd_t = v(240, col), v(242, col)
    # fixed: Expert Delhivery / XB
    dl = [p["shares"]["del"][i] * D[i] for i in range(n)]
    xb = [p["shares"]["xb"][i] * D[i] for i in range(n)]
    # captive: tied to parents
    vm = [0.0] * n; vm[MI] = valmo
    at = [0.0] * n; at[AM] = ats
    w = {i: SEED_EK[i] * D[i] for i in SEED_EK}; sw = sum(w.values())
    ek = [0.0] * n
    for i in SEED_EK: ek[i] = ekart * w[i] / sw
    fixed = [dl[i] + xb[i] + vm[i] + at[i] + ek[i] for i in range(n)]
    over = [(ROWS[i], round(fixed[i] / D[i], 4)) for i in range(n) if fixed[i] > D[i] + 1e-9]
    # Delhivery Others-row lever if flexible supply does not fit
    head = [D[i] - fixed[i] for i in range(n)]
    lever = 0.0
    short = sfx_t + bd_t - sum(max(h, 0) for h in head)
    if short > 0:
        lever = min(short + 1e-6, dl[OT]); dl[OT] -= lever; head[OT] += lever
    # IPF for SFX / BD within row headroom
    x = {"sfx": [SEED_SFX[i] * D[i] for i in range(n)], "bd": [SEED_BD[i] * D[i] for i in range(n)]}
    tot = {"sfx": sfx_t, "bd": bd_t}
    for _ in range(20000):
        for j in x:
            s = sum(x[j]); x[j] = [a * tot[j] / s for a in x[j]]
        worst = 0
        for i in range(n):
            s = x["sfx"][i] + x["bd"][i]
            if s > max(head[i], 0) + 1e-10:
                f = max(head[i], 0) / s; x["sfx"][i] *= f; x["bd"][i] *= f; worst = max(worst, s - head[i])
        if worst < 1e-8 and all(abs(sum(x[j]) - tot[j]) < 1e-8 for j in x):
            break
    # ---- public-filing sense band: Meesho = 45-65% of Shadowfax volume (Shadowfax RHP: Meesho ~48-49% of revenue)
    LO, HI = 0.45, 0.65
    flags = []
    sx = x["sfx"]
    room = lambda i: max(head[i], 0) - sx[i] - x["bd"][i]
    others = [i for i in range(n) if i != MI and SEED_SFX[i] > 0]
    if sx[MI] > HI * sfx_t:
        excess = sx[MI] - HI * sfx_t
        sx[MI] -= excess
        for _ in range(50):
            cap = {i: room(i) for i in others if room(i) > 1e-9}
            if excess < 1e-9 or not cap: break
            wsum = sum(SEED_SFX[i] * D[i] for i in cap)
            moved = 0
            for i in cap:
                add = min(cap[i], excess * SEED_SFX[i] * D[i] / wsum); sx[i] += add; moved += add
            excess -= moved
        if excess > 1e-6:
            sx[MI] += excess; flags.append(f"Meesho share of Shadowfax held above 65% - no room elsewhere ({excess:.2f} Mn)")
    elif sx[MI] < LO * sfx_t:
        need = min(LO * sfx_t - sx[MI], room(MI))
        if need > 1e-9:
            take = need; wsum = sum(sx[i] for i in others)
            for i in others: sx[i] -= take * sx[i] / wsum
            sx[MI] += need
        if sx[MI] < LO * sfx_t - 1e-6:
            flags.append(f"Meesho share of Shadowfax {sx[MI]/sfx_t:.0%} < 45% band - Meesho row is full (Valmo {valmo/D[MI]:.0%} + Delhivery + XB)")
    mf = (sx[MI] + sx[FK]) / sfx_t
    if not (0.65 <= mf <= 0.90): flags.append(f"Meesho+Flipkart share of Shadowfax {mf:.0%} outside 65-90% band")
    resid = [D[i] - fixed[i] - x["sfx"][i] - x["bd"][i] for i in range(n)]
    resid[OT] = D[OT] - (dl[OT] + xb[OT] + x["sfx"][OT] + x["bd"][OT])
    col_err = max(abs(sum(x[j]) - tot[j]) for j in x)
    out[m] = dict(ds_col=col, dvf_col=p["dvf_col"], dem=D, xb_mk=p["xb_mk"], dsrc=p["dsrc"], xsrc=p["xsrc"],
                  amt={"del": dl, "xb": xb, "sfx": x["sfx"], "bd": x["bd"], "valmo": vm, "ekart": ek, "ats": at},
                  ek_w={str(i): w[i] / sw for i in w}, resid=resid, lever=lever, over=over, col_err=col_err, flags=flags)
    shr = lambda a: [a[i] / D[i] for i in range(n)]
    print(f"{m}: SFX share of Meesho {x['sfx'][MI]/D[MI]:.1%} (v1 seed {SEED_SFX[MI]:.1%}) | SFX FK {x['sfx'][FK]/D[FK]:.1%} | "
          f"SFX vol mix: Meesho {x['sfx'][MI]/sfx_t:.0%} FK {x['sfx'][FK]/sfx_t:.0%} Oth {x['sfx'][OT]/sfx_t:.0%} | "
          f"Amazon SFX+BD {(x['sfx'][AM]+x['bd'][AM])/D[AM]:.1%} | Others3PL total {sum(resid):.2f} min row {min(r/D[i] for i,r in enumerate(resid)):+.3f} "
          f"| lever {lever:.2f} | col err {col_err:.1e} | Ekart/(FK+My+Sh) {ekart/(D[FK]+D[MY]+D[SH]):.1%} | flags {flags}")
json.dump({"rows": ROWS, "out": out}, open(os.path.join(T, "sxd_v2.json"), "w"), indent=1)
