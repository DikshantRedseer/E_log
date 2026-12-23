"""Rebalance Shadowfax / BlueDart / Captive client allocations per month (Oct'26 pattern as seed) so that
column totals = supply totals and every client row <= 100%. Delhivery 'Others - ecom, D2C' is the last lever."""
import os, json

T = os.environ["TEMP"]
P = json.load(open(os.path.join(T, "sxd_plan.json")))
ROWS, plan = P["rows"], P["plan"]
OCT = {"sfx": [0.2092, 0.02, 0.0196, 0.06, 0.01, 0.0217, 0.0275, 0.0961],
       "bd": [0, 0.0212, 0.0376, 0.0434, 0.01, 0.0556, 0.0698, 0.0795],
       "cap": [0.5112, 0, 0, 0.843, 0.86, 0.7912, 0.8541, 0]}
MIN_OTHER3PL = 0.0  # residual 'Others' share may not go below this
OCT_DEL_OTH = 0.6507


def solve(p):
    D = p["dem"]; n = len(D)
    sh = p["shares"]
    del_amt = [sh["del"][i] * D[i] for i in range(n)]
    xb_amt = [sh["xb"][i] * D[i] for i in range(n)]
    tot = {"sfx": p["sfx_tot"], "bd": p["bd_tot"], "cap": p["cap_tot"]}
    flex_total = sum(tot.values())
    # Delhivery Others-row lever: free headroom if total flexible supply exceeds headroom
    head = [D[i] * (1 - MIN_OTHER3PL) - del_amt[i] - xb_amt[i] for i in range(n)]
    shortfall = flex_total - sum(head)
    lever = 0.0
    if shortfall > 0:
        cut = min(shortfall + 1e-6, del_amt[7])
        del_amt[7] -= cut; lever = cut
        head = [D[i] * (1 - MIN_OTHER3PL) - del_amt[i] - xb_amt[i] for i in range(n)]
    x = {j: [OCT[j][i] * D[i] for i in range(n)] for j in tot}
    for _ in range(5000):
        for j in tot:  # column fit
            s = sum(x[j]); f = tot[j] / s if s else 0
            x[j] = [v * f for v in x[j]]
        over = 0.0
        for i in range(n):  # row cap
            s = sum(x[j][i] for j in tot)
            if s > head[i] + 1e-9:
                f = max(head[i], 0) / s
                for j in tot: x[j][i] *= f
                over = max(over, s - head[i])
        col_err = max(abs(sum(x[j]) - tot[j]) for j in tot)
        if over < 1e-7 and col_err < 1e-7:
            break
    col_err = max(abs(sum(x[j]) - tot[j]) for j in tot)
    resid = [D[i] - del_amt[i] - xb_amt[i] - sum(x[j][i] for j in tot) for i in range(n)]
    return dict(del_amt=del_amt, xb_amt=xb_amt, x=x, resid=resid, lever=lever, col_err=col_err)


for m, p in plan.items():
    r = solve(p)
    D = p["dem"]
    p["final"] = {"del": [a / d for a, d in zip(r["del_amt"], D)], "xb": [a / d for a, d in zip(r["xb_amt"], D)],
                  "sfx": [a / d for a, d in zip(r["x"]["sfx"], D)], "bd": [a / d for a, d in zip(r["x"]["bd"], D)],
                  "cap": [a / d for a, d in zip(r["x"]["cap"], D)]}
    p["final_resid"] = [a / d for a, d in zip(r["resid"], D)]
    p["lever"] = r["lever"]
    p["del_total_final"] = sum(r["del_amt"])
    print(f"{m}: Del total {p['del_total_final']:.3f} (lever cut {r['lever']:.3f}) | col err {r['col_err']:.2e} | "
          f"min row resid {min(p['final_resid']):+.4f} | Others3PL total {sum(r['resid']):.3f} | "
          f"Meesho cap {p['final']['cap'][0]:.3f} sfx {p['final']['sfx'][0]:.3f} | Amazon cap {p['final']['cap'][6]:.3f}")
json.dump(P, open(os.path.join(T, "sxd_plan.json"), "w"), indent=1)
