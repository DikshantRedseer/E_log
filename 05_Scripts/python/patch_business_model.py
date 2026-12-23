p = "build-client-analysis-dec25-oct26.mjs"
s = open(p, encoding="utf-8").read()


def rep(a, b, count=1):
    global s
    assert s.count(a) == count, (a[:70], s.count(a))
    s = s.replace(a, b)


rep("dObsOverlap: 0, xObsOverlap: 0, dObsPre: 0, dObsAll: 0, monthKeys: new Set(),",
    "dObsOverlap: 0, xObsOverlap: 0, dObsPre: 0, dObsAll: 0, monthKeys: new Set(), dCats: new Set(),")
rep('''  if (record.carrier === "Delhivery") {
    client.dNames.add(record.name);''', '''  if (record.carrier === "Delhivery") {
    client.dNames.add(record.name);
    if (record.sourceCategory) client.dCats.add(record.sourceCategory);''')

cls = r'''
// ---------- Business model (B2C / B2B / Marketplace / Others) ----------
const BM_MARKETPLACE = /^(meesho|ftpl|flipkart|amazon|snapdeal|shopsy|jiomart|tatacliq|shopclues|paytmmall|nykaa|ajio|myntra|firstcry|purplle|1mg|apollo|pharmeasy|netmeds|truemeds|naaptol|nushop|smytten|hopscotch|tirabeauty|healthkart|limeroad|citymall|dealshare|glowroad|bigbasket|zepto|blinkit|swiggy|instamart|reliancedigital|croma|vijaysales)/;
const BM_PHARMA = /^(1mg|apollo|pharmeasy|netmeds|truemeds)/;
const BM_SOCIAL = /^(nushop|citymall|dealshare|glowroad|meesho|ftpl)/;
const BM_B2B = /(superstorebynykaa|^udaan|moglix|industrybuying|jumbotail|ofbusiness|bijnis|kiranaclub|wholesale|distributor|tradeindia|indiamart)/;
const BM_BFSI = /(bank|sbicard|creditcard|debitcard|^cred(?!ence)|phonepe|^paytm(?!mall)|bharatpe|finserv|financ|insurance|^ongrid|pinelabs|ausmall|mailroom|welcomekit)/;
const BM_LOGI = /(shiprocket|shiproket|kartrocket|nimbus|ithink|shipway|shipfast|shipmozo|selloship|rapidshyp|^velocity|^goex|^tensor|eflogistic|^prozo|wareiq|eshopbox|shipdelight|shipclues|bigship|shipeaso|xpressbeeswallet|delhiverydirect|^fedex|aramex|^dhl|bluedart|ecomexpress|logistic|courier|cargo|supplychain|^fynd)/;
const BM_LOGI_CATS = ["Shiprocket", "KartRocket", "Kart Rocket", "Nimbus", "Nushop", "Fedex", "Shipstreak"];
function businessModelFor(c) {
  const k = normalize(c.key);
  const raws = [...c.dNames, ...c.xNames].map((x) => String(x).toUpperCase());
  if (/-other-accounts$/.test(c.key)) return ["Others", "Unidentified / aggregated accounts"];
  if (BM_B2B.test(k)) return ["B2B", "B2B commerce / wholesale supply to businesses"];
  if (BM_MARKETPLACE.test(k)) {
    if (BM_PHARMA.test(k)) return ["Marketplace", "E-pharmacy / health platform"];
    if (BM_SOCIAL.test(k)) return ["Marketplace", "Social / value commerce platform"];
    return ["Marketplace", c.clientType === "Horizontal" ? "Horizontal marketplace" : "Vertical marketplace / e-tailer"];
  }
  if (c.dCats.has("BFSI") || c.subcategory === "Financial Services" || BM_BFSI.test(k)) return ["Others", "BFSI - card / device / document dispatch"];
  if (c.subcategory === "Logistics / Platform Account" || BM_LOGI.test(k) || BM_LOGI_CATS.some((x) => c.dCats.has(x))) {
    return ["Others", "Logistics aggregator / 3PL / fulfilment"];
  }
  if (raws.some((r) => /\bFRANCHIS|\bC2C\b|COURIER/.test(r))) return ["Others", "Courier franchise / C2C counter"];
  if (c.clientType === "D2C Player") return ["B2C", "D2C brand"];
  if (raws.some((r) => /^[0-9A-F]{6}-.*-DO$/.test(r))) return ["B2C", "Small online seller (self-serve '-do' account)"];
  if (c.category && c.category !== "Others") return ["B2C", `Brand / retailer selling to consumers (${c.category})`];
  if (c.subcategory === "Health & Pharma") return ["B2C", "Health / pharma seller"];
  return ["B2C", "Online seller / brand (default - not individually verified)"];
}
'''
rep("// ---------- Clients ----------", cls + "\n// ---------- Clients ----------")
rep("    note: assigned.note,\n", "    note: assigned.note,\n    dCats: client.dCats,\n")
rep("const clientByKey = new Map(clients.map((x) => [x.key, x]));",
    "for (const c of clients) { const [bm, bmd] = businessModelFor(c); c.businessModel = bm; c.businessModelDetail = bmd; }\nconst clientByKey = new Map(clients.map((x) => [x.key, x]));")

# Client Mapping: AJ = Business Model, AK = Detail
rep('''"Observed Delhivery Shipments Dec'25-Oct'26 (Lakh)", "ASP Type"];''',
    '''"Observed Delhivery Shipments Dec'25-Oct'26 (Lakh)", "ASP Type", "Business Model (B2C / B2B / Marketplace / Others)", "Business Model - Detail"];''')
rep("24, 36, 60, 24, 16, 60, 24, 22, 22, 12] });", "24, 36, 60, 24, 16, 60, 24, 22, 22, 12, 20, 42] });")
rep('''      { v: c.aspType, fill: c.aspType === "Actual" ? colors.lightGreen : colors.lightYellow },
''', '''      { v: c.aspType, fill: c.aspType === "Actual" ? colors.lightGreen : colors.lightYellow },
      c.businessModel, c.businessModelDetail,
''')

# Monthly Client Analysis
rep('''  "Mapping Confidence", "Research Notes / Rationale",
];''', '''  "Mapping Confidence", "Research Notes / Rationale",
  "Business Model (B2C / B2B / Marketplace / Others)", "Business Model - Detail",
];''')
rep("18, 18, 12, 18, 18, 24, 14, 70, 70, 16, 60] });\n  ws.getColumn(21).hidden = true;",
    "18, 18, 12, 18, 18, 24, 14, 70, 70, 16, 60, 20, 42] });\n  ws.getColumn(21).hidden = true;")
rep('''      d.key, c.aspType, c.aspSource, c.shareBasis, c.confidence, c.note ?? "",
''', '''      d.key, c.aspType, c.aspSource, c.shareBasis, c.confidence, c.note ?? "",
      { f: `'Client Mapping'!AJ${mr}`, v: c.businessModel }, { f: `'Client Mapping'!AK${mr}`, v: c.businessModelDetail },
''')

# Cumulative Client Analysis
rep('''  "Total Funding Raised to Date", "Funding Rounds", "Company Research Status", "Company Research Notes", "Company Source IDs",
];''', '''  "Total Funding Raised to Date", "Funding Rounds", "Company Research Status", "Company Research Notes", "Company Source IDs",
  "Business Model (B2C / B2B / Marketplace / Others)", "Business Model - Detail",
];''')
rep("70, 70, 16, 60, 16, 40, 12, 40, 40, 40, 24, 36, 60, 24] });", "70, 70, 16, 60, 16, 40, 12, 40, 40, 40, 24, 36, 60, 24, 20, 42] });")
rep('''      ...profileValues.map((v, j) => ({ f: `'Client Mapping'!${profileCols[j]}${mr}`, v })),
''', '''      ...profileValues.map((v, j) => ({ f: `'Client Mapping'!${profileCols[j]}${mr}`, v })),
      { f: `'Client Mapping'!AJ${mr}`, v: c.businessModel }, { f: `'Client Mapping'!AK${mr}`, v: c.businessModelDetail },
''')

# Read Me
rep('''    ["Sheet guide",''', '''    ["Business model", "Every client is tagged Marketplace (multi-brand platforms: Meesho, Flipkart, Amazon, Nykaa, Ajio, Myntra, FirstCry, e-pharmacies, etc.), B2C (brands and online sellers shipping to consumers - D2C is included here), B2B (supply to businesses, e.g. Superstore by Nykaa, Udaan, Moglix) or Others (logistics aggregators / 3PLs, BFSI card & document dispatch, courier franchises / C2C, unidentified). 'Business Model - Detail' gives the sub-type. Small sellers without a verified identity default to B2C."],
    ["Sheet guide",''')

# run summary for review
rep('''console.log(JSON.stringify({
  outputPath,''', '''{
  const vol = new Map();
  for (const d of monthlyMeta) { const k = d.client.businessModel + " | " + d.client.businessModelDetail; vol.set(k, (vol.get(k) ?? 0) + d.dObs + d.xObs); }
  console.log("BUSINESS MODEL volume (lakh, Dec-Oct, Del+XB): " + JSON.stringify([...vol].sort((a, b) => b[1] - a[1]).map(([k, v]) => [k, +v.toFixed(1)])));
  console.log("TOP CLIENTS:\\n" + cumulativeMeta.slice(0, 160).map((d) => `${d.client.name} => ${d.client.businessModel} / ${d.client.businessModelDetail}`).join("\\n"));
}
console.log(JSON.stringify({
  outputPath,''')
rep('const outputPath = path.join(root, "Delhivery_XpressBees_Client_Level_Analysis_Dec25-Oct26.xlsx");',
    'const outputPath = process.env.OUT_PATH || path.join(root, "Delhivery_XpressBees_Client_Level_Analysis_Dec25-Oct26.xlsx");')
assert chr(8) not in s
open(p, "w", encoding="utf-8").write(s)
print("patched")
