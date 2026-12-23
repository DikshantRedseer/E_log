"""Sense-check the Delhivery top-75 Final workbook: fix sheet issues, flag W (Delhivery shipments / SimilarWeb visits)
> 100% in red, add a client-level reason for every row, and re-embed the XpressBees lookup sheets."""
import re, shutil, copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import CellIsRule
import os
ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # project root (05_Scripts/python -> root)
os.chdir(ROOT)

FINAL = "03_Outputs/Top 75 Clients/Delhivery_Top75_Clients_Jul'26-Sep26_Final.xlsx"
XBSRC = "03_Outputs/Top 75 Clients/Delhivery_Top75_Clients_Jul'26-Sep26_Updated.xlsx"
MONTHS = ["Jul'26", "Aug'26", "Sep'26"]
RED, RED_F = "FFC7CE", "9C0006"
AMB, AMB_F = "FFEB9C", "9C5700"
GRN, GRN_F = "C6EFCE", "006100"
GREY = "EDEDED"
fill = lambda c: PatternFill("solid", fgColor=c)

# ---------------- client knowledge: type + what drives the ratio ----------------
AGG = "AGG"; BFSI = "BFSI"; MKT = "MKT"; APP = "APP"; D2C = "D2C"; DS = "DS"; UNK = "UNK"
NOTES = {
    # benchmarked marketplaces / platforms
    "Meesho (FTPL)": (MKT, "Value marketplace; FTPL is Meesho's logistics entity. Covered by benchmark total shipments / MTU."),
    "Flipkart": (MKT, "Horizontal marketplace with captive Ekart; Delhivery is a small overflow partner (~4-5% of benchmark shipments)."),
    "Amazon": (MKT, "Horizontal marketplace with captive ATS; Delhivery ~4% of benchmark shipments. Amazon is not an XpressBees client."),
    "Nykaa": (MKT, "Beauty + fashion e-tailer (app-first). Delhivery is a primary partner (~45% of benchmark shipments)."),
    "Ajio": (MKT, "Reliance fashion e-tailer; Delhivery + XpressBees are both large partners."),
    "Snapdeal": (MKT, "Value marketplace; Delhivery is its main partner (30-50% of benchmark shipments)."),
    "Myntra": (MKT, "Fashion e-tailer with captive Ekart; Delhivery only ~1% (heavy/large items)."),
    "JioMart": (MKT, "Reliance marketplace; benchmark MTU available, no SimilarWeb test."),
    "Purplle": (MKT, "Beauty e-tailer (app-first); benchmark MTU available."),
    "FirstCry": (MKT, "Kids e-tailer; XpressBees is its larger partner (~10-14 lakh vs Delhivery 2-4 lakh)."),
    "Tata 1mg": (MKT, "E-pharmacy; benchmark MTU available."),
    "Apollo": (MKT, "Apollo 24|7 e-pharmacy; benchmark MTU available."),
    "H&M": (D2C, "Fashion brand: own site/app plus marketplace listings; benchmark MTU available."),
    "Zara": (D2C, "Fashion brand (Inditex) own site/app; benchmark MTU available."),
    "Mamaearth": (D2C, "BPC brand (Honasa) - own site plus heavy marketplace sales; benchmark MTU available."),
    "mCaffeine": (D2C, "BPC brand - own site plus marketplaces; benchmark MTU available."),
    "Dfs Plumgoodness": (D2C, "Plum BPC brand (DFS = Delhivery Fulfilment); benchmark MTU available."),
    # logistics aggregators / 3PL / shipping SaaS
    "KartRocket": (AGG, "KartRocket = Shiprocket's legal entity (Bigfoot Retail). Shipping aggregator for lakhs of small sellers; shiprocket.in is a seller-login / marketing site, so visits do not generate shipments. Same domain as 'Shiprocket' - visits are double-used."),
    "Shiprocket": (AGG, "Shipping aggregator - ships for lakhs of SME sellers across couriers (also 19-23 lakh on XpressBees). Web visits are seller logins, not buyer orders."),
    "Nimbus": (AGG, "NimbusPost - shipping aggregator for SME / dropship sellers; website is a seller panel."),
    "iThink Logistics": (AGG, "Shipping aggregator (multi-courier SaaS); website is a seller panel, merchant orders come via API."),
    "Shipway": (AGG, "Shipping aggregator / post-purchase SaaS; merchant shipments via API."),
    "Shipfast": (AGG, "Shipping aggregator account; merchant shipments via API."),
    "Prozo": (AGG, "Prozo - warehousing / fulfilment 3PL for brands; ships its clients' orders, website is B2B."),
    "Wareiq": (AGG, "WareIQ - e-commerce fulfilment 3PL for D2C brands; website is B2B."),
    "RapidShyp": (AGG, "Shipping aggregator for SME sellers."),
    "Shipmozo": (AGG, "Shipping aggregator for SME sellers."),
    "Selloship": (AGG, "Shipping aggregator / reseller platform for small sellers."),
    "Velocity": (AGG, "Velocity Shipping - aggregator account (franchise / SME sellers)."),
    "GoEx": (AGG, "GoEx - shipping aggregator account."),
    "Tensor": (AGG, "Tensor Logistics - logistics franchise / aggregator."),
    "EF Logistics": (AGG, "EF Logistics - logistics franchise / C2C aggregator."),
    "Swift": (AGG, "Swift - shipping aggregator / franchise account."),
    "Itl": (AGG, "ITL - logistics account (franchise / aggregator)."),
    "Exyte": (AGG, "Exyte - logistics franchise (also an XpressBees franchise partner)."),
    "Delhivery Direct": (AGG, "Delhivery's own retail / walk-in (Delhivery Direct) channel - not a client brand."),
    "Fynd": (AGG, "Fynd (Reliance) - omnichannel commerce platform shipping for many brands' stores; fynd.com is a B2B/SaaS site."),
    "Nushop": (AGG, "Nushop - social-commerce reseller app (app-only); no web data."),
    "FedEx": (AGG, "FedEx export / import hand-overs - carrier partner, not an e-commerce client."),
    "SHP": (UNK, "Unidentified account code (SHP 25 / SHP 50 surface slabs) - likely an aggregator / franchise; cannot be sense-checked."),
    "SRMSP": (UNK, "Unidentified account code (SRMSP) - likely an aggregator / marketplace partner; cannot be sense-checked."),
    "ANKW": (UNK, "Unidentified account code (ANKW) - not resolvable to a public brand."),
    "Cloud": (UNK, "Unidentified 'CLOUD B2C' account - not resolvable to a public brand."),
    "Dotkey": (UNK, "Unidentified account (Dotkey) - no public site data."),
    "Dslr": (UNK, "Unidentified account (DSLR surface) - no public site data."),
    "Abstract Imp": (UNK, "Unidentified account - no public site data."),
    "Jiffyworld500Surface": (UNK, "Jiffy World - small seller / reseller account; no web data."),
    # BFSI / non-e-commerce dispatch
    "Axis Bank": (BFSI, "Bank dispatch (credit / debit cards, welcome kits, RTO of cards) - not e-commerce orders, so website visits are irrelevant."),
    "SBI Card": (BFSI, "Credit-card and statement dispatch - not e-commerce orders."),
    "CRED": (BFSI, "CRED - card dispatch / rewards store; app-first (cred.club web visits are tiny vs app)."),
    "PhonePe": (BFSI, "PhonePe - POS/EDC devices, QR standees and their reverse pickups; app-first."),
    "Paytm": (BFSI, "Paytm - Soundbox / EDC device dispatch and returns; app-first."),
    "Ongrid": (BFSI, "OnGrid - background-verification / KYC document movement (secured shipments) - not e-commerce."),
    "Sr Bfsi": (BFSI, "Shiprocket BFSI account - card / document dispatch for financial institutions."),
    # app-first / omni platforms
    "Naaptol": (APP, "TV home-shopping + app; most orders come from TV call-centre and app, which SimilarWeb (web only) does not capture. XpressBees also carries 1.6-1.9 lakh."),
    "Savana": (APP, "Savana (Urbanic group) - app-first fast-fashion; web is a small share of traffic."),
    "Shein": (APP, "Shein India (Reliance) - app-first; XpressBees carries more than Delhivery."),
    "HealthKart": (APP, "Nutrition e-tailer, large app and offline-store base."),
    "Smytten": (APP, "Trial/sampling app - app-first."),
    "Hopscotch": (APP, "Kids fashion - mostly app traffic, so web visits understate demand."),
    "Newme": (APP, "Fast-fashion brand - app/social-led."),
    "Superstore By Nykaa": (AGG, "Nykaa's B2B wholesale arm shipping to retailers - not consumer web orders; no web data."),
    "Tira Beauty": (APP, "Reliance beauty platform - app + stores."),
    "Fnp": (APP, "Ferns N Petals - gifting site/app; mixed own-fleet delivery."),
    "Physics Wallah": (APP, "Ed-tech: ships books / study material to students; pw.live traffic is mostly video learning, so the ratio is naturally tiny."),
    "Lenskart": (APP, "Eyewear omnichannel (app + 2,000+ stores); stores and app orders are not in web visits."),
    # direct selling
    "Herbalife": (DS, "Direct-selling (MLM): distributors order through the distributor portal / app and supply consumers offline, so public website visits understate orders."),
    # D2C brands
    "Gharsoaps": (D2C, "Ghar Soaps - D2C soap / personal-care brand. Own website gets only 0.02-0.04 Mn visits, so the volume must come from marketplace orders it self-ships (Meesho / Amazon Easy-Ship / Flipkart), social commerce (Instagram / WhatsApp) or B2B resellers."),
    "Traya": (D2C, "Hair-care D2C (consult-led, subscription repeat orders)."),
    "Mosaic Wellness": (D2C, "Man Matters / Be Bodywise / Little Joys - D2C wellness (app + web)."),
    "Discover Pilgrim": (D2C, "Pilgrim - D2C beauty brand (own site + marketplaces)."),
    "The Souled Store": (D2C, "D2C fashion brand (site + app)."),
    "Hyphen": (D2C, "Hyphen - D2C skincare brand."),
    "boAt": (D2C, "boAt (Imagine Marketing) - D2C electronics; most sales on marketplaces."),
    "Bombay Shaving Co": (D2C, "D2C grooming brand."),
    "Arvindinternet": (D2C, "Arvind Internet (NNNOW) - fashion brands' e-commerce."),
    "Sudathi": (D2C, "Sudathi - D2C saree / ethnic-wear brand."),
    "Sanyasi": (D2C, "Sanyasi Ayurveda - D2C wellness brand (marketplace-heavy)."),
    "Incnut": (D2C, "Incnut Digital - D2C brand portfolio account."),
    "Scalemint": (D2C, "Scalemint - D2C brand roll-up (multiple brands)."),
    "Newtap": (D2C, "Newtap - D2C/social-commerce brand account; no web data."),
    "RashanBox": (D2C, "RashanBox - grocery / staples D2C account; no web data."),
    "Poptech": (D2C, "Poptech - D2C electronics accessories; no web data."),
    "Fixfeels": (D2C, "Fixfeels - D2C account (dropdash); no web data."),
    "Wayuvega": (D2C, "Wayuvega - C2C / reseller account; no web data."),
    "Idam": (D2C, "Idam - D2C brand shipping via Shiprocket (SR) channels; no web data."),
    "Ketch": (D2C, "Ketch - D2C menswear brand shipping via Shiprocket (SR) channels; no web data."),
    "The Jewellery": (D2C, "The Jewellery - D2C jewellery seller accounts; no web data."),
    "Zerakimarketingllp [seller fb8428]": (D2C, "Zeraki Marketing LLP - single seller account (likely marketplace / social seller); no web data."),
}
# categories for clients whose Aug/Sep category lookup returns "null" (not in Jul top 75)
CAT_FIX = {"Jiffyworld500Surface": "Others", "EF Logistics": "Others", "Swift": "Others", "Itl": "Others", "Sanyasi": "D2C",
           "Selloship": "Others", "Lenskart": "D2C", "Dotkey": "Others", "Sr Bfsi": "Others", "Paytm": "Others",
           "Incnut": "D2C", "Scalemint": "D2C", "Sudathi": "D2C", "Dslr": "Others"}

VERDICT = {
    AGG: "Ratio is NOT a valid test - aggregator / 3PL volume belongs to its merchants, not to website visitors. Exclude from the SimilarWeb check; volume is plausible.",
    BFSI: "Ratio is NOT a valid test - non-e-commerce dispatch (cards / devices / documents). Volume is plausible.",
    APP: "Web visits understate demand (app / TV / store-led); a high ratio is explainable.",
    DS: "Distributor-led ordering - website visits understate demand; volume plausible.",
    D2C: "Own-website ratio should be low (typical visit-to-order conversion 1-5%).",
    MKT: "Use the benchmark columns (O / V) rather than SimilarWeb.",
    UNK: "Account not identified - cannot be sense-checked.",
}


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


# ---------------- load (formulas) + cached values ----------------
shutil.copyfile(FINAL, FINAL.replace(".xlsx", "_backup_before_sensecheck.xlsx"))
wb = openpyxl.load_workbook(FINAL)
vals = openpyxl.load_workbook(FINAL, data_only=True)

# ---------------- 1. re-embed XB sheets, point formulas inside the workbook ----------------
src = openpyxl.load_workbook(XBSRC)
for name in ["XB Raw Client Data", "XB Client Summary"]:
    if name in wb.sheetnames:
        del wb[name]
    s, t = src[name], wb.create_sheet(name)
    for row in s.iter_rows():
        for c in row:
            if c.value is None and not c.has_style:
                continue
            n = t.cell(c.row, c.column, c.value)
            if c.has_style:
                n.font, n.fill, n.alignment, n.number_format = copy.copy(c.font), copy.copy(c.fill), copy.copy(c.alignment), c.number_format
    for k, d in s.column_dimensions.items():
        t.column_dimensions[k].width = d.width
    for m in s.merged_cells.ranges:
        t.merge_cells(str(m))
    t.freeze_panes = s.freeze_panes
    t.auto_filter.ref = s.auto_filter.ref
assert src["XB Client Summary"].max_row == 131, src["XB Client Summary"].max_row
for m in MONTHS:
    ws = wb[f"{m} Top 75"]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and "[1]" in c.value:
                v = c.value.replace(f"'[1]{m.replace(chr(39), chr(39) * 2)} Top 75'!", "")
                v = v.replace("'[1]XB Client Summary'", "'XB Client Summary'")
                assert "[1]" not in v, v
                c.value = v
wb._external_links = []

# ---------------- 2-5. per-month fixes, flags and reasons ----------------
summary = []
for m in MONTHS:
    ws, wv = wb[f"{m} Top 75"], vals[f"{m} Top 75"]
    vcol = {"Jul'26": "Q", "Aug'26": "R", "Sep'26": "S"}[m]
    # Jul: same definition as Aug/Sep; Jul SimilarWeb is NA so fall back to Aug visits
    if m == "Jul'26":
        ws["W3"] = "Total Del. Shipment / SimilarWeb (Jul visits NA -> Aug visits used)"
        for r in range(4, 79):
            ws[f"W{r}"] = f'=IFERROR((G{r}/10)/IF(ISNUMBER(Q{r}),Q{r},R{r}),"")'
    # headers for new columns
    heads = {"AE": "Del+XB Shipments per MTU (x)", "AF": "Sense-Check Flag", "AG": "Reason / Commentary (sense check)"}
    for col, h in heads.items():
        c = ws[f"{col}3"]; c.value = h
        c.font = Font(bold=True, color="FFFFFF"); c.fill = fill("17324D"); c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.column_dimensions["AE"].width = 14; ws.column_dimensions["AF"].width = 22; ws.column_dimensions["AG"].width = 120
    for r in range(4, 79):
        name = wv[f"B{r}"].value
        g = num(wv[f"G{r}"].value) or 0
        xb = num(wv[f"AB{r}"].value)
        u = g + (xb or 0)
        n_, p_ = num(wv[f"N{r}"].value), num(wv[f"P{r}"].value)
        visits = num(wv[f"{vcol}{r}"].value)
        if m == "Jul'26" and visits is None:
            visits = num(wv[f"R{r}"].value)
        w = (g / 10) / visits if visits else None
        # category fix
        if str(wv[f"C{r}"].value) == "null" and name in CAT_FIX:
            ws[f"C{r}"] = CAT_FIX[name]
        typ, note = NOTES.get(name, (UNK, "No client profile available."))
        # MTU check
        ws[f"AE{r}"] = f'=IFERROR(U{r}/P{r},"")'; ws[f"AE{r}"].number_format = '0.00"x"'
        mtu_x = u / p_ if p_ else None
        bench_x = n_ / p_ if (n_ and p_) else None
        xbtxt = f"XpressBees adds {xb:.2f} lakh (Del+XB {u:.2f} lakh)." if xb else "No XpressBees volume for this client (NA)."
        if w is not None:
            base = f"Delhivery {g:.2f} lakh ({g / 10:.2f} Mn) vs {visits:.2f} Mn SimilarWeb visits = {w:.0%}{' (Aug visits, Jul NA)' if m == 'Jul' + chr(39) + '26' and num(wv[f'Q{r}'].value) is None else ''}."
            if w > 1:
                flag = "RED - >100%"
                if typ == D2C:
                    verdict = ("NOT plausible from its own website: every shipment would need more than one site visit. The volume can only be real if it comes "
                               "from marketplace self-ship, social commerce or B2B; validate with the brand's marketplace GMV / order data before using.")
                else:
                    verdict = VERDICT[typ]
            elif w > 0.2:
                flag = "AMBER - 20-100%"
                verdict = VERDICT[typ] if typ != D2C else "High for a D2C site (normal 1-5%); likely marketplace / app orders also ship via Delhivery - check."
            else:
                flag = "OK - <20%"
                verdict = "Within a normal web visit-to-shipment range." if typ in (D2C, APP, MKT, DS) else VERDICT[typ]
            reason = f"{base} {note} {xbtxt} {verdict}"
        elif typ == MKT and n_:
            share = u / n_
            flag = "RED - Del+XB >100% of client" if share > 1 else ("OK - benchmark" if share <= 0.8 else "AMBER - Del+XB >80% of client")
            reason = (f"No SimilarWeb test (benchmark client). Del+XB = {u:.2f} lakh = {share:.0%} of benchmark total shipments ({n_:.1f} lakh); "
                      f"Delhivery alone {g / n_:.0%}. {note} {xbtxt} " + ("Shares are within 100%, consistent." if share <= 1 else "Carrier volume exceeds the client's total - check the benchmark."))
        elif p_:
            peer = 1.7  # benchmarked marketplaces carry ~1.3-3.0 shipments per MTU (median ~1.7, incl. RTO / RVP)
            if mtu_x > 2.5:
                flag = "RED - shipments >> MTU"
            elif mtu_x > peer:
                flag = "AMBER - shipments > MTU norm"
            else:
                flag = "OK - vs MTU"
            reason = (f"No SimilarWeb data; checked against benchmark MTU {p_:.2f} lakh: Del+XB {u:.2f} lakh = {mtu_x:.2f}x MTU "
                      f"(benchmarked e-tailers ship ~1.3-3.0x MTU incl. RTO/RVP, median ~1.7x). {note} {xbtxt} "
                      + ("Two carriers alone already exceed a typical total - either the MTU benchmark is understated, or the account includes "
                         "store replenishment / marketplace orders. Check before use." if mtu_x > peer else "Consistent with the MTU benchmark."))
        elif typ == MKT and not p_ and str(wv[f"T{r}"].value).startswith("In Benchmarks"):
            flag = "GREY - benchmark missing"
            reason = (f"Column T says 'In Benchmarks' but MTU (P) is blank for {m} (it is filled in Jul), so no sense check is possible. Fill the {m} MTU. {note} {xbtxt}")
        else:
            flag = "GREY - no web / benchmark data"
            reason = f"No SimilarWeb or benchmark data, so it cannot be sense-checked. {note} {xbtxt} {VERDICT[typ] if typ in (AGG, BFSI, UNK) else ''}".strip()
        if name == "Mamaearth" and m != "Jul'26" and not p_:
            flag = "GREY - benchmark missing"
            reason = (f"Column T says 'In Benchmarks' but MTU (P) is blank for {m} (Jul has 4.31 lakh). Fill the {m} MTU to sense-check. {note} {xbtxt}")
        ws[f"AF{r}"] = flag
        ws[f"AG{r}"] = reason
        ws[f"AG{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        colr = {"RED": (RED, RED_F), "AMB": (AMB, AMB_F), "OK ": (GRN, GRN_F), "GRE": (GREY, "595959")}[flag[:3]]
        ws[f"AF{r}"].fill = fill(colr[0]); ws[f"AF{r}"].font = Font(bold=True, color=colr[1])
        if flag.startswith("RED") and w is not None and w > 1:
            ws[f"W{r}"].fill = fill(RED); ws[f"W{r}"].font = Font(bold=True, color=RED_F)
            ws[f"B{r}"].fill = fill(RED)
        summary.append((m, name, flag, w, mtu_x, typ))
    # live conditional format on W so changes re-flag automatically
    ws.conditional_formatting.add("W4:W78", CellIsRule(operator="greaterThan", formula=["1"], fill=fill(RED), font=Font(bold=True, color=RED_F)))
    ws.conditional_formatting.add("W4:W78", CellIsRule(operator="between", formula=["0.2", "1"], fill=fill(AMB), font=Font(color=AMB_F)))
    for r in range(4, 79):
        ws[f"W{r}"].number_format = "0%"
        ws.row_dimensions[r].height = 60

# ---------------- sheet-level notes ----------------
if "Sense Check Notes" in wb.sheetnames:
    del wb["Sense Check Notes"]
sn = wb.create_sheet("Sense Check Notes", 1)
sn.column_dimensions["A"].width = 30; sn.column_dimensions["B"].width = 130
sn["A1"] = "Sense Check - Method and Issues Found"; sn["A1"].font = Font(bold=True, size=14, color="FFFFFF"); sn["A1"].fill = fill("17324D")
sn.merge_cells("A1:B1")
lines = [
    ("Test (column W)", "Delhivery shipments (Mn) / SimilarWeb monthly visits (Mn). A shipment needs at least one order, and web conversion is normally 1-5%, so W > 100% is impossible from web traffic alone. RED fill = W > 100%; AMBER = 20-100%; the conditional format updates live."),
    ("Flag / Reason (AF / AG)", "Every top-75 row now has a flag and a reason: what the client does, Delhivery vs SimilarWeb, XpressBees volume for the same client, and whether the number makes sense."),
    ("Second test (AE)", "Del+XB shipments per benchmark MTU for clients without SimilarWeb data. Benchmarked e-tailers ship ~1.3-3.0x their MTU incl. RTO / RVP (median ~1.7x), so two carriers alone above ~1.7x is flagged."),
    ("Why W > 100% happens", "(1) Shipping aggregators / 3PLs (Shiprocket, KartRocket, iThink, Prozo, WareIQ, Nimbus): the website is a seller panel, so shipments are their merchants' orders - the test does not apply. "
                             "(2) App / TV / store-led businesses (Naaptol, Hopscotch, Lenskart): SimilarWeb measures web only. "
                             "(3) BFSI / device dispatch (Axis, SBI Card, CRED, PhonePe, Paytm): not e-commerce orders. "
                             "(4) D2C brands that self-ship marketplace or social orders (Gharsoaps): the volume is not driven by their own site - validate."),
    ("Fix 1 - Jul W formula", "Jul W was =Q/(N/10) (visits / benchmark shipments), a different metric from Aug/Sep =(G/10)/visits, and Jul visits (Q) are NA for every client. Jul W now uses the Aug/Sep definition with Aug visits as the nearest proxy (labelled in W3)."),
    ("Fix 2 - XpressBees links", "XB columns Y-AD pointed to an external file (…Updated_backup_before_XB.xlsx on SharePoint). 'XB Raw Client Data' and 'XB Client Summary' are now inside this workbook and the XLOOKUPs point to them, so the file is self-contained."),
    ("Fix 3 - Category 'null'", "Aug/Sep category XLOOKUPs return 'null' for clients not in the Jul top 75 (Lenskart, Paytm, Selloship, Swift, ITL, Dotkey, etc.); those are now filled."),
    ("Open item - Mamaearth MTU", "Mamaearth is marked 'In Benchmarks' but MTU is blank for Aug and Sep (Jul = 4.31 lakh) - flagged GREY; fill the MTU to complete the check."),
    ("Open item - SimilarWeb Jul", "Column Q (SimilarWeb visits Jul'26) is NA for every client; add Jul visits to replace the Aug proxy."),
    ("Open item - shared domain", "KartRocket and Shiprocket both use shiprocket.in visits (KartRocket is Shiprocket's legal entity), so the same visits are counted twice; for aggregators the test is not meaningful anyway."),
]
for i, (a, b) in enumerate(lines, start=3):
    sn.cell(i, 1, a).font = Font(bold=True); sn.cell(i, 1).alignment = Alignment(vertical="top", wrap_text=True)
    sn.cell(i, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
    sn.row_dimensions[i].height = 75 if len(b) > 300 else 45
r0 = len(lines) + 5
sn.cell(r0, 1, "RED / AMBER clients").font = Font(bold=True)
hdr = ["Month", "Client", "Flag", "W (Del ship / visits)", "Del+XB per MTU", "Type"]
for j, h in enumerate(hdr, 1):
    c = sn.cell(r0 + 1, j, h); c.font = Font(bold=True, color="FFFFFF"); c.fill = fill("17324D")
for k in "CDEF":
    sn.column_dimensions[k].width = 22
rr = r0 + 2
for m, name, flag, w, mx, typ in summary:
    if flag.startswith(("RED", "AMBER")):
        for j, v in enumerate([m, name, flag, w, mx, {AGG: "Aggregator / 3PL", BFSI: "BFSI dispatch", APP: "App / TV / store-led", DS: "Direct selling", D2C: "D2C brand", MKT: "Benchmarked", UNK: "Unidentified"}[typ]], 1):
            c = sn.cell(rr, j, v)
            if j == 4 and isinstance(v, float): c.number_format = "0%"
            if j == 5 and isinstance(v, float): c.number_format = '0.00"x"'
        sn.cell(rr, 3).fill = fill(RED if flag.startswith("RED") else AMB)
        rr += 1

wb.save(FINAL)
print("saved")
for s in summary:
    if s[2].startswith(("RED", "AMBER", "GREY - bench")):
        print(s[0], s[1], s[2], None if s[3] is None else round(s[3], 2), None if s[4] is None else round(s[4], 2), s[5])
missing = sorted({s[1] for s in summary if s[1] not in NOTES})
print("no profile:", missing)
