"""Compute Supply x Demand blocks Nov'25-Sep'26 using the Oct'26 method; save plan JSON for the Excel writer."""
import os, json
import openpyxl
from openpyxl.utils import column_index_from_string as ci, get_column_letter as gl

T = os.environ["TEMP"]
inp = json.load(open(os.path.join(T, "sxd_inputs.json")))
dm = openpyxl.load_workbook(os.path.join(T, "dm.xlsx"), data_only=True, read_only=True)
ds = dm["Demand_Shipped U 141025"]
dvf = dm["Demand_vF"]
DS = {r: list(r_) for r, r_ in zip(range(1, 260), ds.iter_rows(min_row=1, max_row=259, values_only=True))}
DVF = {r: list(r_) for r, r_ in zip(range(1, 20), dvf.iter_rows(min_row=1, max_row=19, values_only=True))}

MONTHS = ["Nov'25", "Dec'25", "Jan'26", "Feb'26", "Mar'26", "Apr'26", "May'26", "Jun'26", "Jul'26", "Aug'26", "Sep'26", "Oct'26"]
DS_COL = {m: gl(ci("CR") + i) for i, m in enumerate(MONTHS)}
DVF_COL = {m: gl(ci("DC") + i) for i, m in enumerate(MONTHS)}
assert DS[4][ci("CR") - 1] == "Nov'25" and DS[4][ci("DC") - 1] == "Oct'26"
assert DVF[4][ci("DN") - 1] == "Oct'26" and DVF[4][ci("DC") - 1] == "Nov'25", (DVF[4][ci("DC") - 1], DVF[4][ci("DN") - 1])

ROWS = ["Meesho", "Ajio", "Nykaa Group", "Flipkart", "Shopsy", "Myntra", "Amazon", "Others - ecom, D2C"]
DS_ROW = {"Meesho": 161, "Ajio": 162, "Nykaa Group": 166, "Flipkart": 164, "Myntra": 165, "Amazon": 163}
# user's Oct'26 shares (SupplyXDemand_VF CY62:DA69) and Delhivery Others-row share
OCT_SFX = [0.2092, 0.02, 0.0196, 0.06, 0.01, 0.0217, 0.0275, 0.0961]
OCT_BD = [0, 0.0212, 0.0376, 0.0434, 0.01, 0.0556, 0.0698, 0.0795]
OCT_CAP = [0.5112, 0, 0, 0.843, 0.86, 0.7912, 0.8541, 0]
OCT_DEL_OTH = 0.6507

v = lambda r, m: float(DS[r][ci(DS_COL[m]) - 1] or 0)
plan = {}
for m in MONTHS:
    dem = {k: v(DS_ROW[k], m) for k in DS_ROW}
    dem["Shopsy"] = float(DVF[16][ci(DVF_COL[m]) - 1])
    total = v(172, m)
    dem["Others - ecom, D2C"] = total - sum(dem[k] for k in ROWS[:-1])
    sfx_tot, bd_tot = v(240, m), v(242, m)
    cap_tot = v(243, m) + v(244, m) + v(245, m)
    # Delhivery named + Marketplace+B2C (nearest month for Nov'25 = Dec'25 scaled by Delhivery supply)
    if m in inp["del_named"]:
        dn, dmk, dsrc = inp["del_named"][m], inp["del_mkb2c"][m], "Expert"
    else:
        f = v(239, m) / v(239, "Dec'25")
        dn = {k: x * f for k, x in inp["del_named"]["Dec'25"].items()}
        dmk, dsrc = inp["del_mkb2c"]["Dec'25"] * f, f"Dec'25 Expert x {f:.4f} (Delhivery supply {m}/Dec'25)"
    # XpressBees (nearest = Jul'26 scaled by XB supply) before Jul'26
    if m in inp["xb_named"]:
        xn, xmk, xsrc = inp["xb_named"][m], inp["xb_mkb2c"][m], "Expert"
    else:
        f = v(241, m) / v(241, "Jul'26")
        xn = {k: x * f for k, x in inp["xb_named"]["Jul'26"].items()}
        xmk, xsrc = inp["xb_mkb2c"]["Jul'26"] * f, f"Jul'26 Expert x {f:.4f} (XpressBees supply {m}/Jul'26)"
    sh = {c: [0.0] * 8 for c in ("del", "xb", "sfx", "bd", "cap")}
    for i, k in enumerate(ROWS[:-1]):
        sh["del"][i] = dn.get(k, 0) / dem[k] if dem[k] else 0
        sh["xb"][i] = xn.get(k, 0) / dem[k] if dem[k] else 0
    oth = dem["Others - ecom, D2C"]
    xb_oth = max(xmk - sum(xn.values()), 0)
    sh["xb"][7] = xb_oth / oth
    del_rem = dmk - sum(dn.get(k, 0) for k in ROWS[:-1])
    sh["del"][7] = min(OCT_DEL_OTH, del_rem / oth)
    dem_list = [dem[k] for k in ROWS]
    ksfx = sfx_tot / sum(s * d for s, d in zip(OCT_SFX, dem_list))
    kbd = bd_tot / sum(s * d for s, d in zip(OCT_BD, dem_list))
    kcap = cap_tot / sum(s * d for s, d in zip(OCT_CAP, dem_list))
    sh["sfx"] = [s * ksfx for s in OCT_SFX]
    sh["bd"] = [s * kbd for s in OCT_BD]
    sh["cap"] = [s * kcap for s in OCT_CAP]
    resid = [1 - sum(sh[c][i] for c in sh) for i in range(8)]
    plan[m] = dict(ds_col=DS_COL[m], dvf_col=DVF_COL[m], dem=dem_list, total=total, sfx_tot=sfx_tot, bd_tot=bd_tot, cap_tot=cap_tot,
                   xb_mk=xmk, del_mk=dmk, del_named=[dn.get(k, 0) for k in ROWS[:-1]], xb_named=[xn.get(k, 0) for k in ROWS[:-1]],
                   ksfx=ksfx, kbd=kbd, kcap=kcap, shares=sh, resid=resid, dsrc=dsrc, xsrc=xsrc,
                   del_total=sum(sh["del"][i] * dem_list[i] for i in range(8)), del_oth_capped=del_rem / oth > OCT_DEL_OTH)
    print(f"{m}: demand {total:.1f} | Del total {plan[m]['del_total']:.2f} (Mk+B2C {dmk:.2f}{', Others capped' if plan[m]['del_oth_capped'] else ''}) "
          f"| XB {xmk:.2f} | SFX k={ksfx:.3f} BD k={kbd:.3f} Cap k={kcap:.3f} | Others3PL row min {min(resid):+.3f} "
          f"| Others3PL total {sum(r * d for r, d in zip(resid, dem_list)):.2f}")
    neg = [(ROWS[i], round(resid[i], 3)) for i in range(8) if resid[i] < -1e-9]
    if neg:
        print("   NEGATIVE residual rows:", neg)
json.dump({"rows": ROWS, "plan": plan}, open(os.path.join(T, "sxd_plan.json"), "w"), indent=1)
