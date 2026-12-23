import ExcelJS from "exceljs";
import XLSX from "xlsx";
import fs from "node:fs";
import path from "node:path";

const root = process.cwd();
const outputPath = path.join(root, "Delhivery_XpressBees_Client_Level_Analysis_Sep26_Final.xlsx");
const delhiveryHistoryPath = path.join(root, "Delhivery-Shipment Share (2).xlsx");
const xpressHistoryPath = path.join(root, "XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx");
const xpressSeptemberPath = xpressHistoryPath;
const delhiveryJulyPath = "C:\\Users\\DikshantGaur\\Downloads\\Delhivery July'26 (3).csv";
const delhiveryAugustPath = "C:\\Users\\DikshantGaur\\Downloads\\Delhi Aug 2026 (2).csv";
const delhiverySeptemberPath = "C:\\Users\\DikshantGaur\\OneDrive - Redseer Strategy Consultants Private Limited\\Desktop\\E-Logistics_Automation\\DelhiV Sep 2026.csv";
const delhiveryOctoberPath = "C:\\Users\\DikshantGaur\\Downloads\\DelhiV Oct 2026 (1).csv";
const xpressOctoberPath = "C:\\Users\\DikshantGaur\\Downloads\\October 1.xlsx";
const modelPath = path.join(root, "src", "data", "allplayers.json");
const eLogInputPath = "C:\\Users\\DikshantGaur\\Downloads\\Elogistics data format- Oct'26 (1).xlsx";

const months = [
  { label: "Jul'26", key: "2026-07", dSheet: "July - FW Raw Data", xFW: "July - FW Raw Data", xRVP: "July - RVP Raw Data" },
  { label: "Aug'26", key: "2026-08", dSheet: "August - FW Raw Data", xFW: "August - FW Raw Data", xRVP: "August - RVP Raw Data" },
  { label: "Sep'26", key: "2026-09", dSheet: "September - FW Raw Data", xFW: "September - FW Raw Data", xRVP: "September - RVP Raw Data" },
  { label: "Oct'26", key: "2026-10", dSheet: "FWD", xFW: "FWD", xRVP: "rvp" },
];
const monthOrder = new Map(months.map((m, i) => [m.label, i]));

const colors = {
  navy: "FF17324D",
  lightBlue: "FFEAF1F7",
  lightGreen: "FFE2F0D9",
  lightYellow: "FFFFF2CC",
  lightCopper: "FFF8E9DF",
  white: "FFFFFFFF",
  ink: "FF202833",
};

const researchSources = [
  {
    id: "SRC-DH-HIST",
    name: "Delhivery historical player analysis",
    url: "",
    evidence: "Delhivery-Shipment Share (2).xlsx, Data Analysis; used for monthly reference totals and named-account context. Detailed September client shipments now come from DelhiV Sep 2026.csv.",
    accessed: "User-provided source workbook",
  },
  {
    id: "SRC-DH-JUL",
    name: "Delhivery July 2026 full client export",
    url: "",
    evidence: "Delhivery July'26 (3).csv; all client rows, Delivered, DTO, RTO, and Total. The Total column reconciles to Delivered + DTO + RTO and to the prior monthly summary.",
    accessed: "User-provided source file",
  },
  {
    id: "SRC-DH-AUG",
    name: "Delhivery August 2026 full client export",
    url: "",
    evidence: "Delhi Aug 2026 (2).csv; all client rows, Delivered, DTO, RTO, and Total. The Total column reconciles to Delivered + DTO + RTO and to the prior monthly summary.",
    accessed: "User-provided source file",
  },
  {
    id: "SRC-DH-SEP",
    name: "Delhivery September 2026 full client export",
    url: "",
    evidence: "DelhiV Sep 2026.csv; 40,713 client rows with Delivered, DTO, RTO and Total. Components sum to 107,973,707 and reconcile exactly to the historical September Data Analysis total.",
    accessed: "User-provided detailed expert source",
  },
  {
    id: "SRC-DH-OCT",
    name: "Delhivery October client shipment export",
    url: "",
    evidence: "DelhiV Oct 2026 (1).csv; all client rows, Delivered, DTO, RTO, and Total. The Total column reconciles to Delivered + DTO + RTO.",
    accessed: "User-provided source file",
  },
  {
    id: "SRC-XB-HIST",
    name: "XpressBees historical client shipment source",
    url: "",
    evidence: "XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx, July-September daily FW/RVP tabs, Client Rollup reconciliation totals, and its Client Group labels (D2C Brands, Horizontal, Vertical, Others).",
    accessed: "User-provided source workbook",
  },
  {
    id: "SRC-XB-OCT",
    name: "XpressBees October daily client shipment source",
    url: "",
    evidence: "October 1.xlsx, FWD and rvp daily tabs; October daily client volumes aggregated for the month, excluding Grand Total rows.",
    accessed: "User-provided source file",
  },
  {
    id: "SRC-XB-SEP-NEW",
    name: "September workbook re-uploaded as Delhivery_September'26 (validated as XpressBees)",
    url: "",
    evidence: "Delhivery_September'26.xlsx has Forward and rvp sheets that match the historical XpressBees September sheets cell by cell, except the already documented duplicate RVP block M54:N72 (1,719 shipments); after exclusion the data reconciles to the XpressBees Client Rollup. This workbook does not contain Delhivery client shipment data.",
    accessed: "User-provided source file; compared 2026-11-24",
  },
  {
    id: "SRC-ASP",
    name: "Existing Logistics Demand ASP methodology",
    url: "",
    evidence: "Logistics Demand_FY26.xlsx / Demand_Data values extracted into src/data/allplayers.json. Latest positive company ASP through Sep'26 is used as the client override; otherwise the prior category-median proxy is applied.",
    accessed: "User-provided source workbook",
  },
  {
    id: "SRC-ELOG-MONTHLY",
    name: "E-logistics monthly player GMV and ASP",
    url: "",
    evidence: "Elogistics data format- Oct'26 (1).xlsx; All players- Jul'26 through All players- Oct'26. Gross GMV is reported in INR crore and ASP in INR. Monthly client ASP uses a matched positive source ASP; Total Items is calculated as GMV (INR crore) × 10,000,000 ÷ ASP.",
    accessed: "User-provided source workbook",
  },
  {
    id: "METH-CLIENT-TYPE",
    name: "Client type classification methodology",
    url: "",
    evidence: "Use the XpressBees Client Rollup Client Group when a canonical client mapping exists; otherwise apply a documented client-specific identity/category classification. Unresolved logistics and account labels default to Others rather than being guessed.",
    accessed: "Analysis methodology, 2026-11-24",
  },
  {
    id: "PUB-FK",
    name: "Flipkart official storefront",
    url: "https://www.flipkart.com/",
    evidence: "The storefront lists multiple departments including Fashion, Mobiles, Electronics, Beauty, Home, Appliances, Toys, and Books. Its account-level shipments do not identify a single merchandise category.",
    accessed: "Official public website checked 2026-11-23",
  },
  {
    id: "PUB-AMZ",
    name: "Amazon India official information",
    url: "https://www.aboutamazon.in/",
    evidence: "Official India site describes Amazon's retail operations; classify as a broad marketplace because the carrier rollups contain no product-level mix.",
    accessed: "Official public website checked 2026-11-23",
  },
  {
    id: "PUB-FC",
    name: "FirstCry official storefront",
    url: "https://www.firstcry.com/",
    evidence: "The site lists baby diapering, feeding, bath and skin care, baby gear, nursery, maternity, clothing, toys, and books; Baby Care is the primary client-level classification.",
    accessed: "Official public website checked 2026-11-23",
  },
  {
    id: "PUB-SR",
    name: "Shiprocket official website",
    url: "https://www.shiprocket.in/",
    evidence: "Describes shipping and e-commerce enablement services; the source account is a logistics/platform account rather than an identifiable merchandise client.",
    accessed: "Official public website checked 2026-11-23",
  },
  {
    id: "PUB-ME",
    name: "Mamaearth official storefront",
    url: "https://mamaearth.in/",
    evidence: "The storefront displays skin-care products such as face wash and scrubs; BPC is used as the primary-business classification, not a confirmed shipment-level product mix.",
    accessed: "Official public website checked 2026-11-23",
  },
  { id: "INC-MEESHO", name: "Meesho funding and company profile", url: "https://inc42.com/company/meesho/funding/", evidence: "Inc42 reports 2015 founding, Meesho Ltd, $1.61bn+ tracked funding and 11 tracked rounds; funding totals are tracker-reported and exclude any later public-market trading.", accessed: "2026-11-24" },
  { id: "INC-NYKAA", name: "Nykaa funding and company profile", url: "https://inc42.com/company/nykaa/funding/", evidence: "Inc42 reports 2012 founding, FSN E-Commerce Ventures Ltd, $156.89m+ tracked funding and 14 tracked rounds; tracked events include secondary/post-IPO transactions.", accessed: "2026-11-24" },
  { id: "INC-SHIPROCKET", name: "Shiprocket funding and company profile", url: "https://inc42.com/company/shiprocket/funding/", evidence: "Inc42 reports 2012 founding, $426.16m+ tracked funding and 12 tracked rounds; funding tracker data through 2024, before Shiprocket's 2026 listing.", accessed: "2026-11-24" },
  { id: "INC-FIRSTCRY", name: "FirstCry funding and company profile", url: "https://inc42.com/company/firstcry/funding/", evidence: "Inc42 reports 2010 founding, Brainbees Solutions Ltd, $1.13bn+ tracked funding and 11 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-SNAPDEAL", name: "Snapdeal funding and company profile", url: "https://inc42.com/company/snapdeal/funding/", evidence: "Inc42 reports 2010 founding, Acevector Ltd, $1.83bn+ tracked funding and 16 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-LENSKART", name: "Lenskart funding and company profile", url: "https://inc42.com/company/lenskart/funding/", evidence: "Inc42 reports 2008 founding, Lenskart Solutions Ltd, $2.12bn+ tracked funding and 23 tracked rounds through 2025.", accessed: "2026-11-24" },
  { id: "INC-PURPLLE", name: "Purplle funding and company profile", url: "https://inc42.com/company/purplle/funding/", evidence: "Inc42 reports 2012 founding, Manash Lifestyle Pvt Ltd, $480.60m+ tracked funding and 16 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-MAMAEARTH", name: "Mamaearth funding and company profile", url: "https://inc42.com/company/mamaearth/funding/", evidence: "Inc42 reports 2016 founding, Honasa Consumer Ltd, $61.32m+ tracked funding and 6 tracked rounds through 2022.", accessed: "2026-11-24" },
  { id: "INC-BOMBAY-SHAVING", name: "Bombay Shaving Company funding and profile", url: "https://inc42.com/company/bombay-shaving-company/funding/", evidence: "Inc42 reports 2015 founding, Visage Lines Personal Care Pvt Ltd, $65.07m+ tracked funding and 10 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-MCAFFEINE", name: "mCaffeine funding and company profile", url: "https://inc42.com/company/mcaffeine/funding/", evidence: "Inc42 reports 2015 founding, PEP Technologies Pvt Ltd, $39.59m+ tracked funding and 5 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-NAAPTOL", name: "Naaptol funding and company profile", url: "https://inc42.com/company/naaptol/funding/", evidence: "Inc42 reports 2008 founding, Naaptol Online Shopping Pvt Ltd, $119.70m+ tracked funding and 5 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-BEWAKOOF", name: "Bewakoof funding and company profile", url: "https://inc42.com/company/bewakoof/funding/", evidence: "Inc42 reports 2012 founding, Bewakoof Brands Pvt Ltd, $49.43m+ tracked funding and 8 tracked rounds.", accessed: "2026-11-24" },
  { id: "INC-BOAT", name: "boAt funding and company profile", url: "https://inc42.com/company/boat/funding/", evidence: "Inc42 reports 2016 founding, Imagine Marketing Ltd, $176.23m+ tracked funding and 8 tracked rounds; IPO filing is not treated as a completed public listing.", accessed: "2026-11-24" },
  { id: "INC-HEALTHKART", name: "HealthKart funding and company profile", url: "https://inc42.com/company/healthkart/funding/", evidence: "Inc42 reports 2011 founding, Bright Lifecare Pvt Ltd, $350.91m+ tracked funding and 8 tracked rounds.", accessed: "2026-11-24" },
  { id: "MKT-MEESHO", name: "Meesho market capitalization and listing", url: "https://www.screener.in/company/MEESHO/consolidated/", evidence: "Screener market-cap snapshot and exchange listing details; market cap ₹117,234 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-NYKAA", name: "Nykaa market capitalization and listing", url: "https://www.screener.in/company/NYKAA/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; market cap ₹102,293 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-SHIPROCKET", name: "Shiprocket market capitalization and listing", url: "https://www.screener.in/company/SHIPROCKET/consolidated/", evidence: "Screener identifies Shiprocket Ltd as listed from 2026-08-19; market cap ₹7,864 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-FIRSTCRY", name: "FirstCry market capitalization and listing", url: "https://www.screener.in/company/FIRSTCRY/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; market cap ₹8,808 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-LENSKART", name: "Lenskart market capitalization and listing", url: "https://www.screener.in/company/LENSKART/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; market cap ₹124,306 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-HONASA", name: "Honasa Consumer market capitalization and listing", url: "https://www.screener.in/company/HONASA/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; market cap ₹17,611 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-RELIANCE", name: "Reliance Industries market capitalization", url: "https://www.screener.in/company/RELIANCE/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; parent market cap ₹1,828,245 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "MKT-AMAZON", name: "Amazon market capitalization", url: "https://companiesmarketcap.com/amazon/marketcap/", evidence: "CompaniesMarketCap snapshot; Amazon.com, Inc market cap US$2.761 trillion in November 2026.", accessed: "2026-11-24" },
  { id: "MKT-INDITEX", name: "Inditex market capitalization", url: "https://companiesmarketcap.com/inditex/marketcap/", evidence: "CompaniesMarketCap snapshot for Inditex, Zara's publicly traded parent; US$199.48 billion in November 2026.", accessed: "2026-11-24" },
  { id: "MKT-HM", name: "H&M market capitalization", url: "https://companiesmarketcap.com/h-m/marketcap/", evidence: "CompaniesMarketCap snapshot for H&M Hennes & Mauritz AB; US$28.32 billion in November 2026.", accessed: "2026-11-24" },
  { id: "MKT-ADIDAS", name: "adidas market capitalization", url: "https://companiesmarketcap.com/adidas/marketcap/", evidence: "CompaniesMarketCap snapshot for adidas AG; US$31.01 billion in November 2026.", accessed: "2026-11-24" },
  { id: "MKT-HERBALIFE", name: "Herbalife market capitalization", url: "https://companiesmarketcap.com/herbalife/marketcap/", evidence: "CompaniesMarketCap snapshot for Herbalife Ltd; US$1.68 billion in November 2026.", accessed: "2026-11-24" },
  { id: "PUB-RELIANCE-RETAIL", name: "Reliance Retail portfolio and JioMart", url: "https://relianceretail.com/reliance-jiomart.html", evidence: "Official Reliance Retail page describes JioMart as its online shopping platform; AJIO and JioMart are treated as group brands/subsidiaries without standalone market caps.", accessed: "2026-11-24" },
  { id: "PUB-WALMART-FLIPKART", name: "Walmart investment in Flipkart", url: "https://corporate.walmart.com/news/2018/05/09/walmart-to-invest-in-flipkart-group-indias-leading-ecommerce-platform", evidence: "Walmart announced its majority investment in Flipkart Group in 2018; used for current parent-company context.", accessed: "2026-11-24" },
  { id: "PUB-HM-REPORT", name: "H&M Group corporate history and annual report", url: "https://hmgroup.com/about-us/", evidence: "H&M Group reports its 1947 founding and public listing on Nasdaq Stockholm; H&M market cap belongs to the group, not the Indian retail subsidiary.", accessed: "2026-11-24" },
  { id: "PUB-INDITEX", name: "Inditex company and brand portfolio", url: "https://www.inditex.com/itxcomweb/en/about-us/our-history", evidence: "Inditex is Zara's public parent; the cited group history supports the parent/brand relationship, not a standalone Zara market cap.", accessed: "2026-11-24" },
  { id: "PUB-ADIDAS", name: "adidas company history", url: "https://www.adidas-group.com/en/about/history", evidence: "Official adidas company history; adidas AG is the publicly listed parent of the Adidas brand.", accessed: "2026-11-24" },
  { id: "PUB-AMAZON", name: "Amazon company history", url: "https://www.aboutamazon.com/about-us", evidence: "Official Amazon company information; Amazon.com, Inc was founded in 1994 and is publicly listed (NASDAQ: AMZN).", accessed: "2026-11-24" },
  { id: "PUB-FLIPKART-ABOUT", name: "Flipkart company information", url: "https://www.flipkart.com/about-us", evidence: "Company history and marketplace identity; Flipkart began in 2007 and remains unlisted as a standalone company.", accessed: "2026-11-24" },
  { id: "PUB-AJIO", name: "AJIO / Reliance Retail company information", url: "https://www.ajio.com/", evidence: "Official AJIO store; classified as a Reliance Retail fashion brand, without a standalone company or market capitalization.", accessed: "2026-11-24" },
  { id: "PUB-MYNTRA", name: "Myntra company and acquisition history", url: "https://www.myntra.com/", evidence: "Official Myntra store; business is part of Flipkart Group following Flipkart's 2014 acquisition. Parent context also linked to Walmart's 2018 announcement.", accessed: "2026-11-24" },
  { id: "PUB-SBICARD", name: "SBI Card company history and listing", url: "https://www.sbicard.com/en/who-we-are/about-us.page", evidence: "SBI Card states it was launched in 1998 by State Bank of India and GE Capital. Screener identifies the publicly listed company as a subsidiary of SBI.", accessed: "2026-11-24" },
  { id: "MKT-SBICARD", name: "SBI Cards listing and market-cap snapshot", url: "https://www.screener.in/company/SBICARD/consolidated/", evidence: "Confirms NSE/BSE listing and SBI subsidiary relationship; a current market-cap value was not available in the retrieved snapshot, so no number is asserted.", accessed: "2026-11-24" },
  { id: "MKT-PHYSICSWALLAH", name: "Physicswallah market capitalization and listing", url: "https://www.screener.in/company/PWL/consolidated/", evidence: "Screener market-cap snapshot and NSE/BSE listing; market cap ₹40,672 crore at the 2026-11-23 close.", accessed: "2026-11-24" },
  { id: "PUB-SHEIN", name: "SHEIN official storefront", url: "https://www.shein.com/", evidence: "Official fashion storefront used to identify the brand and category only; it does not establish a legal-entity funding history or standalone valuation.", accessed: "2026-11-24" },
  { id: "PUB-TIRA", name: "Tira Beauty official storefront", url: "https://www.tirabeauty.com/", evidence: "Official beauty storefront used to identify the brand/category only; legal ownership and financial information are not established by this source.", accessed: "2026-11-24" },
];

const aliases = new Map([
  ["ftpl", "meesho"],
  ["meesho", "meesho"],
  ["shiprocketallaccounts", "shiprocket"],
  ["kartrocket", "kartrocket"],
  ["firstcryallaccounts", "firstcry"],
  ["firstcrycom", "firstcry"],
  ["handm", "hm"],
  ["hmhennesmauritzretailprivatelimited", "hm"],
  ["mamaearth", "mamaearth"],
  ["myglamm", "myglamm"],
  ["mymglamm", "myglamm"],
  ["nykaa", "nykaa"],
  ["amazon", "amazon"],
  ["amazonexgrocery", "amazon"],
  ["flipkart", "flipkart"],
  ["ajio", "ajio"],
  ["myntra", "myntra"],
  ["shipstreak", "shipstreak"],
  ["nimbus", "nimbus"],
  ["nushop", "nushop"],
]);
const reviewedClients = {
  flipkart: {
    category: "Others",
    subcategory: "General / Other",
    method: "Official public catalog",
    note: "Broad multi-category marketplace; no product-level shipment split is available, so it is not assigned to Electronics alone.",
    sourceIds: ["PUB-FK"],
  },
  amazon: {
    category: "Others",
    subcategory: "General / Other",
    method: "Official public company information",
    note: "Broad retail marketplace; no product-level shipment mix is available in the carrier sources.",
    sourceIds: ["PUB-AMZ"],
  },
  firstcry: {
    category: "Baby Care",
    subcategory: "Baby Care",
    method: "Official public catalog",
    note: "Baby- and child-focused retailer; clothing, toys, books, and maternity products are also in its catalog.",
    sourceIds: ["PUB-FC"],
  },
  shiprocket: {
    category: "Others",
    subcategory: "Logistics / Platform Account",
    method: "Official public company information",
    note: "E-commerce shipping and enablement platform account, not an identifiable merchandise client.",
    sourceIds: ["PUB-SR"],
  },
  mamaearth: {
    category: "BPC",
    subcategory: "BPC",
    method: "Official public catalog",
    note: "Personal-care and skin-care brand; BPC is a primary-business classification, not a confirmed shipment-level product mix.",
    sourceIds: ["PUB-ME"],
  },
  sbicards: {
    category: "Others",
    subcategory: "Financial Services",
    method: "Official company history and listing",
    note: "Credit-card issuer; shipments may represent card/document dispatch rather than merchandise orders.",
    sourceIds: ["PUB-SBICARD", "MKT-SBICARD"],
  },
  physicswallah1: {
    category: "Others",
    subcategory: "Education & Learning",
    method: "Public company profile",
    note: "Edtech company; shipment source does not identify whether parcels are books, course materials, or other items.",
    sourceIds: ["MKT-PHYSICSWALLAH"],
  },
};
const displayNames = new Map([
  ["meesho", "Meesho"],
  ["flipkart", "Flipkart"],
  ["amazon", "Amazon"],
  ["ajio", "AJIO"],
  ["nykaa", "Nykaa"],
  ["nykaa-fashion", "Nykaa Fashion"],
  ["nykaa-bpc", "Nykaa BPC"],
  ["myntra", "Myntra"],
  ["firstcry", "FirstCry"],
  ["mamaearth", "Mamaearth"],
  ["hm", "H&M"],
  ["shiprocket", "Shiprocket"],
  ["kartrocket", "KartRocket"],
  ["xpressbees-wallet", "XpressBees Wallet"],
  ["delhivery-other-accounts", "Delhivery Others (aggregate)"],
]);

const normalize = (value) => String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
const eLogPlayerAliases = new Map([
  ["az", "amazon"],
  ["amazonexgrocery", "amazon"],
  ["fk", "flipkart"],
  ["flipkartexgrocery", "flipkart"],
  ["meeshoexgrocery", "meesho"],
  ["shopsyexgrocery", "shopsy"],
]);
const eLogPlayerKey = (name) => eLogPlayerAliases.get(normalize(name)) ?? normalize(name);
const eLogInputWorkbook = XLSX.readFile(eLogInputPath, { cellFormula: false, cellStyles: false });
const eLogRecords = [];
for (const month of months) {
  const sheetName = `All players- ${month.label}`;
  const ws = eLogInputWorkbook.Sheets[sheetName];
  if (!ws) throw new Error(`E-log source sheet missing for ${month.label}: ${sheetName}`);
  const range = XLSX.utils.decode_range(ws["!ref"]);
  for (let c = 2; c <= range.e.c; c++) {
    const player = ws[XLSX.utils.encode_cell({ r: 2, c })]?.v;
    if (typeof player !== "string" || !player.trim()) continue;
    const gmvValue = ws[XLSX.utils.encode_cell({ r: 3, c })]?.v;
    const aspValue = ws[XLSX.utils.encode_cell({ r: 5, c })]?.v;
    const numericInput = (value) => typeof value === "number" && Number.isFinite(value) ? value : "-";
    eLogRecords.push({
      month: month.label,
      player: player.trim(),
      playerKey: eLogPlayerKey(player),
      gmvCr: numericInput(gmvValue),
      asp: numericInput(aspValue),
      sourceFile: path.basename(eLogInputPath),
      sourceSheet: sheetName,
    });
  }
}
const eLogRecordByMonthKey = new Map(
  eLogRecords.map((record) => [`${record.month}|${record.playerKey}`, record]),
);
const companyProfileAliases = new Map();
const addCompanyProfile = (aliases, profile) => {
  for (const alias of aliases) companyProfileAliases.set(normalize(alias), profile);
};
addCompanyProfile(["meesho", "ftpl"], {
  companyName: "Meesho Ltd",
  foundedYear: "2015",
  companySize: "Public; market cap ₹117,234 crore at 2026-11-23 close",
  parentCompany: "Meesho Ltd (listed entity)",
  fundingRaised: "US$1.61bn+ tracked by Inc42; not an audited cumulative financing figure",
  fundingRounds: "11 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Market capitalization is a point-in-time value and will change. Inc42's tracked funding is not treated as an audited company disclosure.",
  sourceIds: ["INC-MEESHO", "MKT-MEESHO"],
});
addCompanyProfile(["amazon", "amazonexgrocery"], {
  companyName: "Amazon.com, Inc.",
  foundedYear: "1994",
  companySize: "Public (NASDAQ: AMZN); market cap US$2.761tn in Nov 2026",
  parentCompany: "Amazon.com, Inc. (listed parent)",
  fundingRaised: "Not presented as startup funding; public-company financing is not comparable",
  fundingRounds: "Not applicable to a mature public issuer",
  researchStatus: "Researched; official company identity and public-market snapshot",
  researchNotes: "Shipment source does not identify product mix within this broad marketplace.",
  sourceIds: ["PUB-AMAZON", "MKT-AMAZON"],
});
addCompanyProfile(["flipkart"], {
  companyName: "Flipkart Group / Flipkart Internet Pvt Ltd",
  foundedYear: "2007",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Walmart Inc. (majority owner of Flipkart Group)",
  fundingRaised: "Not consistently comparable; group financing includes multiple investment transactions",
  fundingRounds: "Not independently reconciled in the sources reviewed",
  researchStatus: "Researched; founding year and parent ownership sourced",
  researchNotes: "Broad marketplace with no product-level shipment split in the carrier files.",
  sourceIds: ["PUB-FLIPKART-ABOUT", "PUB-WALMART-FLIPKART"],
});
addCompanyProfile(["ajio"], {
  companyName: "AJIO (Reliance Retail brand)",
  foundedYear: "Not independently verified",
  companySize: "No standalone market cap; Reliance Industries parent market cap ₹1,828,245 crore at 2026-11-23 close",
  parentCompany: "Reliance Retail / Reliance Industries Ltd",
  fundingRaised: "Not separately disclosed for the brand",
  fundingRounds: "Not applicable to a retail brand",
  researchStatus: "Researched; brand and listed-parent context",
  researchNotes: "AJIO is treated as a brand/business within Reliance Retail; the group market cap is not AJIO's standalone valuation.",
  sourceIds: ["PUB-AJIO", "PUB-RELIANCE-RETAIL", "MKT-RELIANCE"],
});
addCompanyProfile(["jiomart"], {
  companyName: "JioMart (Reliance Retail business)",
  foundedYear: "Not independently verified",
  companySize: "No standalone market cap; Reliance Industries parent market cap ₹1,828,245 crore at 2026-11-23 close",
  parentCompany: "Reliance Retail / Reliance Industries Ltd",
  fundingRaised: "Not separately disclosed for the business",
  fundingRounds: "Not applicable to a retail business",
  researchStatus: "Researched; official business and listed-parent context",
  researchNotes: "The parent-company market cap is not a standalone valuation of JioMart.",
  sourceIds: ["PUB-RELIANCE-RETAIL", "MKT-RELIANCE"],
});
addCompanyProfile(["nykaa", "nykaa-fashion", "nykaa-bpc"], {
  companyName: "FSN E-Commerce Ventures Ltd (Nykaa; includes Nykaa Fashion)",
  foundedYear: "2012",
  companySize: "Public (NSE: NYKAA); market cap ₹102,293 crore at 2026-11-23 close",
  parentCompany: "FSN E-Commerce Ventures Ltd (listed entity)",
  fundingRaised: "US$156.89m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "14 tracked by Inc42",
  researchStatus: "Researched; company facts include tracker-reported funding",
  researchNotes: "Nykaa Fashion and Nykaa BPC are business segments, not separate legal issuers; market cap applies to FSN E-Commerce Ventures Ltd.",
  sourceIds: ["INC-NYKAA", "MKT-NYKAA"],
});
addCompanyProfile(["shiprocket", "shiprocketallaccounts"], {
  companyName: "Shiprocket Ltd",
  foundedYear: "2012",
  companySize: "Public; market cap ₹7,864 crore at 2026-11-23 close",
  parentCompany: "Shiprocket Ltd (listed entity)",
  fundingRaised: "US$426.16m+ tracked by Inc42 through 2024; pre-listing tracker figure",
  fundingRounds: "12 tracked by Inc42 through 2024",
  researchStatus: "Researched; listed status and market-cap snapshot sourced",
  researchNotes: "The shipment account is a shipping/e-commerce enablement platform; funding tracker predates the 2026 listing.",
  sourceIds: ["INC-SHIPROCKET", "MKT-SHIPROCKET", "PUB-SR"],
});
addCompanyProfile(["firstcry", "firstcryallaccounts", "firstcrycom"], {
  companyName: "Brainbees Solutions Ltd (FirstCry)",
  foundedYear: "2010",
  companySize: "Public (NSE: FIRSTCRY); market cap ₹8,808 crore at 2026-11-23 close",
  parentCompany: "Brainbees Solutions Ltd (listed entity)",
  fundingRaised: "US$1.13bn+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "11 tracked by Inc42",
  researchStatus: "Researched; company facts include tracker-reported funding",
  researchNotes: "Baby/child retailer with adjacent categories; market cap applies to the listed parent.",
  sourceIds: ["INC-FIRSTCRY", "MKT-FIRSTCRY", "PUB-FC"],
});
addCompanyProfile(["snapdeal"], {
  companyName: "Acevector Ltd (Snapdeal)",
  foundedYear: "2010",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Acevector Ltd",
  fundingRaised: "US$1.83bn+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "16 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "The account is mapped to Snapdeal; the broad marketplace's order mix is not available in the source files.",
  sourceIds: ["INC-SNAPDEAL"],
});
addCompanyProfile(["lenskart"], {
  companyName: "Lenskart Solutions Ltd",
  foundedYear: "2008",
  companySize: "Public; market cap ₹124,306 crore at 2026-11-23 close",
  parentCompany: "Lenskart Solutions Ltd (listed entity)",
  fundingRaised: "US$2.12bn+ tracked by Inc42 through 2025",
  fundingRounds: "23 tracked by Inc42 through 2025",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Funding totals are tracker-reported; market cap is a point-in-time public-market snapshot.",
  sourceIds: ["INC-LENSKART", "MKT-LENSKART"],
});
addCompanyProfile(["mamaearth"], {
  companyName: "Honasa Consumer Ltd (Mamaearth)",
  foundedYear: "2016",
  companySize: "Public (NSE: HONASA); market cap ₹17,611 crore at 2026-11-23 close",
  parentCompany: "Honasa Consumer Ltd (listed entity)",
  fundingRaised: "US$61.32m+ tracked by Inc42 through 2022",
  fundingRounds: "6 tracked by Inc42 through 2022",
  researchStatus: "Researched; public-market snapshot and tracker-reported funding",
  researchNotes: "Funding tracker may not include all later public-market transactions; market cap is a point-in-time value.",
  sourceIds: ["INC-MAMAEARTH", "MKT-HONASA", "PUB-ME"],
});
addCompanyProfile(["hm", "handm", "hmhennesmauritzretailprivatelimited"], {
  companyName: "H&M Hennes & Mauritz AB",
  foundedYear: "1947",
  companySize: "Public (Nasdaq Stockholm); market cap US$28.32bn in Nov 2026",
  parentCompany: "H&M Hennes & Mauritz AB (listed parent)",
  fundingRaised: "Not presented as startup funding; mature public company",
  fundingRounds: "Not applicable to a mature public issuer",
  researchStatus: "Researched; official group history and market snapshot",
  researchNotes: "The Indian retail account is a local operating entity/brand; market cap refers to the global listed group.",
  sourceIds: ["PUB-HM-REPORT", "MKT-HM"],
});
addCompanyProfile(["myntra"], {
  companyName: "Myntra Designs Pvt Ltd",
  foundedYear: "Not independently verified",
  companySize: "Private / Not Applicable; no standalone market capitalization",
  parentCompany: "Flipkart Group; Walmart Inc. is the majority owner of Flipkart Group",
  fundingRaised: "Not separately reported after acquisition",
  fundingRounds: "Not separately reported",
  researchStatus: "Researched; parent-company context identified",
  researchNotes: "Myntra is a Flipkart Group business; no independent Myntra valuation or funding figure is asserted.",
  sourceIds: ["PUB-MYNTRA", "PUB-WALMART-FLIPKART"],
});
addCompanyProfile(["zara"], {
  companyName: "Zara (Inditex brand)",
  foundedYear: "1975",
  companySize: "No standalone market cap; parent Inditex market cap US$199.48bn in Nov 2026",
  parentCompany: "Industria de Diseño Textil, S.A. (Inditex; publicly traded)",
  fundingRaised: "Not presented as startup funding; mature public-company group",
  fundingRounds: "Not applicable to a retail brand",
  researchStatus: "Researched; brand-parent relationship and parent market snapshot",
  researchNotes: "The cited market cap belongs to Inditex, not to Zara as a standalone brand.",
  sourceIds: ["PUB-INDITEX", "MKT-INDITEX"],
});
addCompanyProfile(["adidas"], {
  companyName: "adidas AG",
  foundedYear: "1949",
  companySize: "Public; market cap US$31.01bn in Nov 2026",
  parentCompany: "adidas AG (listed entity)",
  fundingRaised: "Not presented as startup funding; mature public company",
  fundingRounds: "Not applicable to a mature public issuer",
  researchStatus: "Researched; official company history and market snapshot",
  researchNotes: "Market capitalization is a point-in-time value.",
  sourceIds: ["PUB-ADIDAS", "MKT-ADIDAS"],
});
addCompanyProfile(["herbalife", "herbalifeinternational"], {
  companyName: "Herbalife Ltd",
  foundedYear: "1980",
  companySize: "Public (NYSE: HLF); market cap US$1.68bn in Nov 2026",
  parentCompany: "Herbalife Ltd (listed entity)",
  fundingRaised: "Not presented as startup funding; mature public company",
  fundingRounds: "Not applicable to a mature public issuer",
  researchStatus: "Researched; public-market snapshot",
  researchNotes: "Market capitalization is a point-in-time value; account label maps to Herbalife International.",
  sourceIds: ["MKT-HERBALIFE"],
});
addCompanyProfile(["sbicards", "sbicard"], {
  companyName: "SBI Cards & Payment Services Ltd",
  foundedYear: "1998 (SBI Card launch)",
  companySize: "Public (NSE: SBICARD); market cap not captured in the cited snapshot",
  parentCompany: "State Bank of India (subsidiary)",
  fundingRaised: "Not comparable to startup funding; no cumulative figure asserted",
  fundingRounds: "Not applicable to a listed financial-services company",
  researchStatus: "Researched; official history and public listing identified",
  researchNotes: "Carrier shipments may be card/document dispatch, not consumer merchandise GMV.",
  sourceIds: ["PUB-SBICARD", "MKT-SBICARD"],
});
addCompanyProfile(["physicswallah1", "physicswallah"], {
  companyName: "Physicswallah Ltd",
  foundedYear: "Not independently verified",
  companySize: "Public (NSE: PWL); market cap ₹40,672 crore at 2026-11-23 close",
  parentCompany: "Physicswallah Ltd (listed entity)",
  fundingRaised: "Not comparable to startup funding after public listing; no cumulative figure asserted",
  fundingRounds: "Not independently reconciled in the sources reviewed",
  researchStatus: "Researched; listed entity and market-cap snapshot",
  researchNotes: "Edtech account; shipment data does not specify merchandise or course-material mix.",
  sourceIds: ["MKT-PHYSICSWALLAH"],
});
addCompanyProfile(["shein", "sheinb2c"], {
  companyName: "SHEIN (brand/account; operating legal entity unresolved)",
  foundedYear: "Not independently verified",
  companySize: "No standalone market-cap value identified; no valuation asserted",
  parentCompany: "Not verified",
  fundingRaised: "Not verified from a comparable source",
  fundingRounds: "Not verified from a comparable source",
  researchStatus: "Brand identified; legal entity and financial facts unresolved",
  researchNotes: "The public storefront supports fashion classification only; do not infer funding, parent, or valuation from the brand name.",
  sourceIds: ["PUB-SHEIN"],
});
addCompanyProfile(["purplle", "purpllesurfacemepl", "purpllemmdsurfacemepl", "purpllenddexpress"], {
  companyName: "Manash Lifestyle Pvt Ltd (Purplle)",
  foundedYear: "2012",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Manash Lifestyle Pvt Ltd",
  fundingRaised: "US$480.60m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "16 tracked by Inc42",
  researchStatus: "Researched; account aliases mapped to Purplle; tracker estimates",
  researchNotes: "Purplle Surface/MMD/NDD are carrier-account suffixes, not separate companies.",
  sourceIds: ["INC-PURPLLE"],
});
addCompanyProfile(["bombayshavingcompany", "bombayshaving"], {
  companyName: "Visage Lines Personal Care Pvt Ltd (Bombay Shaving Company)",
  foundedYear: "2015",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Visage Lines Personal Care Pvt Ltd",
  fundingRaised: "US$65.07m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "10 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Company-level tracker data; not a shipment-level order mix or valuation.",
  sourceIds: ["INC-BOMBAY-SHAVING"],
});
addCompanyProfile(["mcaffeine", "mccaffeine"], {
  companyName: "PEP Technologies Pvt Ltd (mCaffeine)",
  foundedYear: "2015",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "PEP Technologies Pvt Ltd",
  fundingRaised: "US$39.59m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "5 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Company-level tracker data; not a shipment-level order mix or valuation.",
  sourceIds: ["INC-MCAFFEINE"],
});
addCompanyProfile(["naaptol", "naaptolonlineshoppingprivateltd"], {
  companyName: "Naaptol Online Shopping Pvt Ltd",
  foundedYear: "2008",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Naaptol Online Shopping Pvt Ltd",
  fundingRaised: "US$119.70m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "5 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Company-level tracker data; not a shipment-level order mix or valuation.",
  sourceIds: ["INC-NAAPTOL"],
});
addCompanyProfile(["bewakoof"], {
  companyName: "Bewakoof Brands Pvt Ltd",
  foundedYear: "2012",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Bewakoof Brands Pvt Ltd; acquisition/parent status not independently resolved in cited sources",
  fundingRaised: "US$49.43m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "8 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Parent/acquisition details are left unasserted because the reviewed profile source does not establish current ownership.",
  sourceIds: ["INC-BEWAKOOF"],
});
addCompanyProfile(["boat"], {
  companyName: "Imagine Marketing Ltd (boAt)",
  foundedYear: "2016",
  companySize: "Private / Not Applicable; IPO filing is not treated as a completed listing",
  parentCompany: "Imagine Marketing Ltd",
  fundingRaised: "US$176.23m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "8 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "The tracker reflects a filing status; no public-market capitalization is asserted.",
  sourceIds: ["INC-BOAT"],
});
addCompanyProfile(["healthkart", "healthkart1"], {
  companyName: "Bright Lifecare Pvt Ltd (HealthKart)",
  foundedYear: "2011",
  companySize: "Private / Not Applicable; no standalone public market capitalization",
  parentCompany: "Bright Lifecare Pvt Ltd",
  fundingRaised: "US$350.91m+ tracked by Inc42; tracker total, not an audited financing statement",
  fundingRounds: "8 tracked by Inc42",
  researchStatus: "Researched; funding and rounds are third-party tracker estimates",
  researchNotes: "Company-level tracker data; not a shipment-level order mix or valuation.",
  sourceIds: ["INC-HEALTHKART"],
});
addCompanyProfile(["xpressbees-wallet"], {
  companyName: "XpressBees Wallet (carrier account label)",
  foundedYear: "Not applicable",
  companySize: "Not applicable; operational/carrier account label, not a separately valued company",
  parentCompany: "XpressBees",
  fundingRaised: "Not applicable",
  fundingRounds: "Not applicable",
  researchStatus: "Account type identified; not a merchant company",
  researchNotes: "Do not interpret the account label as a separate merchant or company.",
  sourceIds: ["SRC-XB-HIST"],
});
addCompanyProfile(["tira", "tirabeauty"], {
  companyName: "Tira Beauty (Reliance Retail brand)",
  foundedYear: "Not independently verified",
  companySize: "No standalone public market-cap value verified",
  parentCompany: "Not verified from the cited source",
  fundingRaised: "Not verified from a comparable source",
  fundingRounds: "Not verified from a comparable source",
  researchStatus: "Brand identified; legal ownership and financial details unresolved",
  researchNotes: "The official storefront supports beauty classification only; no parent, founding year, or valuation is inferred.",
  sourceIds: ["PUB-TIRA"],
});
addCompanyProfile(["delhivery-other-accounts"], {
  companyName: "Delhivery Others (aggregate row; not a company)",
  foundedYear: "Not applicable",
  companySize: "Not applicable; aggregated shipment row",
  parentCompany: "Not applicable",
  fundingRaised: "Not applicable",
  fundingRounds: "Not applicable",
  researchStatus: "Aggregate source label; constituent companies unresolved",
  researchNotes: "Underlying clients cannot be attributed from the source aggregate. Do not treat this row as a single company or merchant.",
  sourceIds: ["SRC-DH-HIST"],
});

function companyProfileFor(clientKey, clientName) {
  return companyProfileAliases.get(normalize(clientKey))
    ?? companyProfileAliases.get(normalize(clientName))
    ?? {
      companyName: clientName,
      foundedYear: "Not verified",
      companySize: "Not publicly verified",
      parentCompany: "Not verified",
      fundingRaised: "Not publicly verified",
      fundingRounds: "Not publicly verified",
      researchStatus: "Unresolved account label; no verified company match",
      researchNotes: "The carrier account label may be an alias, brand, subsidiary, or operational account. No reliable entity match was established; values are intentionally not inferred.",
      sourceIds: [],
    };
}
const sourceClientTypeMap = new Map([
  ["d2cbrands", "D2C Player"],
  ["horizontal", "Horizontal"],
  ["vertical", "Vertical"],
  ["others", "Others"],
]);
const horizontalClientKeys = new Set([
  "amazon", "flipkart", "meesho", "snapdeal", "jiomart", "shopsy", "tatacliq", "shopclues", "paytmmall",
]);
const d2cClientKeys = new Set([
  "mamaearth", "mcaffeine", "mccaffeine", "bombayshaving", "bewakoof", "boat", "myglamm", "mymglamm",
  "hyphen", "traya", "sugarcosmetics", "plumgoodness", "beardo", "herbalife", "herbalifeinternational",
  "amwayindia", "realme", "xiaomi", "mimobile", "oneplus",
]);
const verticalClientKeys = new Set([
  "ajio", "nykaa", "nykaa-fashion", "nykaa-bpc", "myntra", "firstcry", "hm", "zara", "lenskart",
  "purplle", "tira", "tirabeauty", "healthkart", "healthkart1", "sephora", "naaptol",
]);
function clientTypeFor(client) {
  const sourceGroups = [...(client.sourceGroups ?? [])];
  const sourceTypes = [...new Set(sourceGroups.map((group) => sourceClientTypeMap.get(normalize(group))).filter(Boolean))];
  if (sourceTypes.length === 1) {
    return {
      clientType: sourceTypes[0],
      clientTypeBasis: `XpressBees Client Rollup Client Group: ${sourceGroups.join("; ")}.`,
    };
  }

  const key = normalize(client.key);
  const name = normalize(client.name);
  const matches = (set) => set.has(key) || set.has(name);
  const conflictNote = sourceTypes.length > 1
    ? ` Conflicting XpressBees Client Group labels (${sourceGroups.join("; ")}); source group was not selected.`
    : "";
  if (matches(horizontalClientKeys)) {
    return {
      clientType: "Horizontal",
      clientTypeBasis: `Known multi-category marketplace classification from the mapped client identity.${conflictNote}`,
    };
  }
  if (matches(d2cClientKeys)) {
    return {
      clientType: "D2C Player",
      clientTypeBasis: `Known brand-led or direct-selling company classification; carrier data does not identify its channel mix.${conflictNote}`,
    };
  }
  if (matches(verticalClientKeys) || (client.category && client.category !== "Others")) {
    return {
      clientType: "Vertical",
      clientTypeBasis: `Category-specialist retailer, marketplace, or brand classification from the mapped client identity/category.${conflictNote}`,
    };
  }
  return {
    clientType: "Others",
    clientTypeBasis: `No defensible D2C, horizontal-marketplace, or vertical classification from the available account identity; defaulted to Others.${conflictNote}`,
  };
}
function cleanClientName(value) {
  const raw = String(value ?? "").trim();
  const cleaned = raw
    .replace(/^[0-9a-f]{6}-/i, "")
    .replace(/(?:\s*-\s*|\s+)(?:do|b2c|surface|air|rvp|qc|sfc(?:\s*\d+\s*gm?)?)\s*$/i, "")
    .trim();
  return cleaned || raw;
}

function clientKey(name, carrier) {
  const rawName = String(name ?? "").trim();
  const raw = normalize(cleanClientName(rawName));
  if (raw === "az") return "amazon";
  if (raw === "fk") return "flipkart";
  if (/^(others?|otheraccounts|allotheraccounts)$/.test(raw)) return `${carrier.toLowerCase()}-other-accounts`;
  if (raw.startsWith("nimbusc") || raw.startsWith("nimbuspost") || raw.startsWith("nimbusdropship")) return "nimbus";
  if (raw.startsWith("shipfast")) return "shipfast";
  if (raw.startsWith("mamaearth")) return "mamaearth";
  if (raw.startsWith("mccaffeine") || raw.startsWith("mcaffeine")) return "mcaffeine";
  if (raw.startsWith("firstcry")) return "firstcry";
  if (raw.startsWith("shiprocket") || raw.startsWith("shiproket")) return "shiprocket";
  if (raw.startsWith("xpressbeeswallet")) return "xpressbees-wallet";
  if (raw.startsWith("prozo")) return "prozo";
  if (raw.startsWith("tensorlogistics")) return "tensor-logistics";
  if (raw.startsWith("hmhennes") || raw === "handm" || raw === "hm") return "hm";
  if (raw.startsWith("nykaafashion")) return "nykaa-fashion";
  if (raw.startsWith("nykaabpc")) return "nykaa-bpc";
  if (raw.startsWith("ftpl")) return "meesho";
  if (raw.startsWith("jiomart")) return "jiomart";
  if (raw.startsWith("kartrocket")) return "kartrocket";
  if (raw.startsWith("myglamm") || raw.startsWith("mymglamm")) return "myglamm";
  if (raw.startsWith("amazon")) return "amazon";
  if (raw.startsWith("flipkart")) return "flipkart";
  if (raw.startsWith("ajio")) return "ajio";
  if (raw.startsWith("myntra")) return "myntra";
  if (raw.startsWith("snapdeal")) return "snapdeal";
  if (raw.startsWith("nykaa")) return "nykaa";
  if (raw.startsWith("meesho")) return "meesho";
  if (raw.startsWith("lenskart")) return "lenskart";
  if (raw.includes("1mg")) return "1mg";
  return aliases.get(raw) ?? raw;
}

function categoryFor(name, sourceCategory, key) {
  const n = `${name} ${key}`.toLowerCase();
  const reviewed = reviewedClients[key];
  if (reviewed) return { ...reviewed, confidence: "Researched" };

  if (/\b(firstcry|baby|infant|diaper)\b/.test(n)) {
    return { category: "Baby Care", subcategory: "Baby Care", confidence: "Medium", method: "Name / brand inference", note: "Baby- and infant-related business; shipment-level product mix is unavailable." };
  }
  if (/\bnykaa[- ]fashion\b/.test(n)) {
    return { category: "Fashion", subcategory: "Fashion", confidence: "Medium", method: "Brand / segment inference", note: "Fashion segment of the Nykaa business; distinct from Nykaa BPC." };
  }
  if (/\b(nykaa|beauty|bpc|cosmetic|skincare|skin care|makeup|soap|bombay shaving|mcaffeine|myglamm|purplle|sephora|sugar cosmetics|plum|beardo|mamaearth|hyphen|traya)\b/.test(n)) {
    return { category: "BPC", subcategory: "BPC", confidence: "Medium", method: "Name / brand inference", note: "Beauty / personal-care business; mixed product lines may be present." };
  }
  if (/\b(fashion|apparel|clothing|garment|wear|myntra|ajio|meesho|shein|zara|lime.?road|bewakoof|souled.?store|newme|savana|biba|zivame|clovia|marks.?and.?spencer|hennes|h&m|handm)\b/.test(n) || sourceCategory.toLowerCase() === "fashion") {
    return { category: "Fashion", subcategory: "Fashion", confidence: sourceCategory.toLowerCase() === "fashion" ? "Source workbook" : "Medium", method: sourceCategory.toLowerCase() === "fashion" ? "XpressBees source category" : "Name / brand inference", note: "Fashion retailer or fashion-led platform; shipment-level merchandise mix is unavailable." };
  }
  if (/\b(mobile|smartphone|phone|realme|mi\.com|xiaomi|oneplus|apple|iphone|samsung mobile)\b/.test(n)) {
    return { category: "Electronics", subcategory: "Mobile", confidence: "Medium", method: "Name / brand inference", note: "Mobile devices; shipment-level product mix may include accessories." };
  }
  if (/\b(appliance|refrigerator|washing machine|microwave|air.?conditioner|croma|reliance digital|vijay sales)\b/.test(n)) {
    return { category: "Electronics", subcategory: "Large & Small Appliances", confidence: "Medium", method: "Name / retailer inference", note: "Appliance-led account; exact product mix is unavailable." };
  }
  if (/\b(electronic|electronics|laptop|computer|tablet|tv|television|audio|camera|circuit|digital)\b/.test(n) || sourceCategory.toLowerCase() === "electronics") {
    return { category: "Electronics", subcategory: "END & ED", confidence: sourceCategory.toLowerCase() === "electronics" ? "Source workbook" : "Medium", method: sourceCategory.toLowerCase() === "electronics" ? "XpressBees source category" : "Name / brand inference", note: "Electronics / digital-device proxy; source does not provide subcategory shipment splits." };
  }
  if (/\b(home|furniture|furnishing|decor|mattress|pepperfry|urban ladder|home centre|homedecor)\b/.test(n)) {
    return { category: "Home & Furniture", subcategory: "Home & Furniture", confidence: "Medium", method: "Name / brand inference", note: "Home furnishing / furniture business." };
  }
  if (/\b(book|books|stationery|publisher|education|physicswallah|toy|toys|general merchandise|snapdeal|naaptol)\b/.test(n)) {
    return { category: "BGM", subcategory: "Books & General Merchandise", confidence: "Low / Medium", method: "Name / business-model inference", note: "Books, learning material or general-merchandise proxy; order mix is unknown." };
  }
  if (/\b(lenskart|eyewear|optical)\b/.test(n)) {
    return { category: "Others", subcategory: "Eyewear", confidence: "Medium", method: "Name / company inference", note: "Eyewear business is outside the requested merchandise categories." };
  }
  if (/\b(shiprocket|shipway|shipfast|shipstreak|nimbus|xpressbees wallet|tensor logistics|fedex|ithink logistics|dropship|nushop|logistics|prozo|cliqfwd|kartrocket)\b/.test(n)) {
    return { category: "Others", subcategory: "Logistics / Platform Account", confidence: "Low", method: "Name / account-type inference", note: "Likely logistics, platform or operational account; not a confirmed single-product merchant." };
  }
  if (/\b(truemeds|1mg|healthmug|qwik meds|pharma|medical|health)\b/.test(n) || normalize(name).includes("1mg") || normalize(name).startsWith("healthkart")) {
    return { category: "Others", subcategory: "Health & Pharma", confidence: "Medium", method: "Name / brand inference", note: "Health / pharmacy is outside the requested named product categories." };
  }
  if (["other", "others"].includes(sourceCategory.toLowerCase())) {
    return { category: "Others", subcategory: "General / Other", confidence: "Source workbook", method: "Source account category", note: "Source workbook classifies this account as Other; name does not support a narrower product category." };
  }
  return { category: "Others", subcategory: "Unclassified", confidence: "Low", method: "Provisional catch-all", note: "Client name does not support a defensible narrower category; review before client reporting." };
}

function safeNumber(value) {
  const n = Number(value);
  return Number.isFinite(n) ? n : 0;
}
function setFormula(cell, formula, result, numFmt) {
  cell.value = { formula, result };
  if (numFmt) cell.numFmt = numFmt;
}
function sumFormula(refs) {
  return refs.length ? `SUM(${refs.join(",")})` : "0";
}
function applyHeader(ws, row, startCol, endCol) {
  for (let c = startCol; c <= endCol; c++) {
    const cell = ws.getCell(row, c);
    cell.font = { bold: true, color: { argb: colors.white } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.navy } };
    cell.alignment = { vertical: "middle", wrapText: true };
  }
}
function title(ws, text, note, endCol) {
  ws.mergeCells(1, 1, 1, endCol);
  ws.getCell(1, 1).value = text;
  ws.getCell(1, 1).font = { bold: true, size: 15, color: { argb: colors.white } };
  ws.getCell(1, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.navy } };
  ws.getCell(1, 1).alignment = { vertical: "middle" };
  ws.getRow(1).height = 25;
  ws.mergeCells(2, 1, 2, endCol);
  ws.getCell(2, 1).value = note;
  ws.getCell(2, 1).font = { italic: true, color: { argb: colors.ink } };
  ws.getCell(2, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightBlue } };
  ws.getCell(2, 1).alignment = { wrapText: true, vertical: "middle" };
  ws.getRow(2).height = 50;
}
function prepareDataSheet(ws, headerRow, lastRow, lastCol, freezeCol = 1, filter = true) {
  ws.views = [{ state: "frozen", ySplit: headerRow, xSplit: freezeCol }];
  ws.getRow(headerRow).height = 40;
  if (filter && lastRow >= headerRow) {
    ws.autoFilter = { from: { row: headerRow, column: 1 }, to: { row: lastRow, column: lastCol } };
  }
}
function addSourceLink(cell, url) {
  cell.value = url ? { text: url, hyperlink: url } : "Internal source workbook";
}
function dateSerialIn2026(value) {
  return typeof value === "number" && value >= 46204 && value <= 46326;
}

for (const file of [delhiveryHistoryPath, xpressHistoryPath, xpressSeptemberPath, delhiveryJulyPath, delhiveryAugustPath, delhiverySeptemberPath, delhiveryOctoberPath, xpressOctoberPath, modelPath, eLogInputPath]) {
  if (!fs.existsSync(file)) throw new Error(`Required source file not found: ${file}`);
}

const dBook = XLSX.readFile(delhiveryHistoryPath, { cellDates: false });
const dSheet = dBook.Sheets["Data Analysis"];
const dGrid = XLSX.utils.sheet_to_json(dSheet, { header: 1, defval: null, raw: true });
const dMonthCols = [];
for (let c = 4; c <= 124; c += 8) {
  const label = String(dGrid[0]?.[c - 3] ?? "").replace(/^July/i, "Jul").replace(/^August/i, "Aug").replace(/^September/i, "Sep");
  if (label.includes("26")) dMonthCols.push({ label, col: c });
}
const dTotalRow = dGrid.findIndex((row) => String(row?.[0] ?? "").trim().toLowerCase() === "total");
if (dTotalRow < 0) throw new Error("Delhivery historical Data Analysis Total row not found.");

const xBook = XLSX.readFile(xpressHistoryPath, { cellDates: false });
const xSepBook = XLSX.readFile(xpressSeptemberPath, { cellDates: false });
const rollup = xBook.Sheets["Client Rollup"];
const xRollupGrid = XLSX.utils.sheet_to_json(rollup, { header: 1, defval: null, raw: true });
const xRollupHeader = xRollupGrid[4] ?? [];
const xpressCategoryByKey = new Map();
const xpressClientGroupsByKey = new Map();
for (let r = 5; r < xRollupGrid.length; r++) {
  const name = String(xRollupGrid[r]?.[0] ?? "").trim();
  if (!name) continue;
  const key = clientKey(name, "XpressBees");
  const category = String(xRollupGrid[r]?.[2] ?? "").trim();
  if (category && !["unclassified", "uncategorized"].includes(category.toLowerCase()) && !xpressCategoryByKey.has(key)) {
    xpressCategoryByKey.set(key, category);
  }
  const group = String(xRollupGrid[r]?.[1] ?? "").trim();
  if (group) {
    if (!xpressClientGroupsByKey.has(key)) xpressClientGroupsByKey.set(key, new Set());
    xpressClientGroupsByKey.get(key).add(group);
  }
}

function rollupTotal(monthLabel) {
  const colName = `${monthLabel} Total`;
  const col = xRollupHeader.indexOf(colName);
  if (col < 0) throw new Error(`XpressBees Client Rollup column not found: ${colName}`);
  return xRollupGrid.slice(5).reduce((total, row) => total + safeNumber(row?.[col]), 0);
}

const rawBuckets = new Map();
function addRawInput(record) {
  const cleanName = String(record.name ?? "").trim();
  if (!cleanName) return;
  const key = clientKey(cleanName, record.carrier);
  const bucketKey = [record.month, record.carrier, cleanName.replace(/\s+/g, " "), record.sourceFile, record.sourceSheet].join("|");
  if (!rawBuckets.has(bucketKey)) {
    rawBuckets.set(bucketKey, {
      month: record.month,
      carrier: record.carrier,
      name: cleanName,
      key,
      sourceCategory: String(record.sourceCategory ?? "").trim(),
      sourceGroup: String(record.sourceGroup ?? "").trim(),
      shipments: 0,
      sourceFile: record.sourceFile,
      sourceSheet: record.sourceSheet,
      sourceLocation: record.sourceLocation ?? "",
      sourceCount: 0,
      note: record.note ?? "",
    });
  }
  const entry = rawBuckets.get(bucketKey);
  entry.shipments += safeNumber(record.shipments);
  entry.sourceCount += safeNumber(record.sourceCount ?? 1);
}

const sourceTotals = new Map();
const delhiveryLegacyTotals = new Map();
for (const month of months.slice(0, 3)) {
  const monthCol = dMonthCols.find((x) => x.label === month.label);
  if (!monthCol) throw new Error(`Delhivery historical month not found: ${month.label}`);
  const reference = safeNumber(dGrid[dTotalRow]?.[monthCol.col]);
  delhiveryLegacyTotals.set(month.label, reference);
}

function loadDelhiveryCsv(filePath, monthLabel) {
  const book = XLSX.readFile(filePath, { cellDates: false });
  const sheet = book.Sheets[book.SheetNames[0]];
  const grid = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: true });
  const headers = (grid[0] ?? []).map((x) => String(x ?? "").trim());
  const col = (name) => {
    const index = headers.indexOf(name);
    if (index < 0) throw new Error(`Delhivery ${monthLabel} CSV column not found: ${name}`);
    return index;
  };
  const nameCol = col("cl");
  const groupCol = col("cl_cat");
  const deliveredCol = col("Delivered");
  const dtoCol = col("DTO");
  const rtoCol = col("RTO");
  const totalCol = col("Total");
  let total = 0;
  let componentTotal = 0;
  let mismatchCount = 0;
  let clientRows = 0;
  for (let r = 1; r < grid.length; r++) {
    const row = grid[r] ?? [];
    const name = String(row[nameCol] ?? "").trim();
    if (!name) continue;
    const delivered = safeNumber(row[deliveredCol]);
    const dto = safeNumber(row[dtoCol]);
    const rto = safeNumber(row[rtoCol]);
    const shipments = safeNumber(row[totalCol]);
    const components = delivered + dto + rto;
    if (shipments !== components) mismatchCount++;
    total += shipments;
    componentTotal += components;
    clientRows++;
    addRawInput({
      month: monthLabel,
      carrier: "Delhivery",
      name,
      sourceCategory: String(row[groupCol] ?? "").trim(),
      sourceGroup: "",
      shipments,
      sourceFile: path.basename(filePath),
      sourceSheet: "CSV",
      sourceLocation: `Row ${r + 1}`,
      note: "",
    });
  }
  if (mismatchCount > 0) throw new Error(`Delhivery ${monthLabel} has ${mismatchCount} row(s) where Total differs from Delivered + DTO + RTO.`);
  const legacyTotal = delhiveryLegacyTotals.get(monthLabel);
  if (legacyTotal != null && total !== legacyTotal) {
    throw new Error(`Delhivery ${monthLabel} full CSV total (${total}) does not match the previous Data Analysis total (${legacyTotal}).`);
  }
  sourceTotals.set(`Delhivery|${monthLabel}`, {
    reference: total,
    basis: "Full client CSV Total column",
    componentTotal,
    note: monthLabel === "Sep'26"
      ? "Detailed Sep'26 client export; Delivered + DTO + RTO reconcile to 107,973,707 and to the historical monthly total."
      : legacyTotal != null
        ? `Full client CSV reconciles to Delivered + DTO + RTO and the legacy Data Analysis total (${legacyTotal}).`
        : "Full client CSV reconciles to Delivered + DTO + RTO; no legacy monthly total was available for comparison.",
  });
  return { total, componentTotal, clientRows, mismatchCount };
}
const delhiveryJulyStats = loadDelhiveryCsv(delhiveryJulyPath, "Jul'26");
const delhiveryAugustStats = loadDelhiveryCsv(delhiveryAugustPath, "Aug'26");
const delhiverySeptemberStats = loadDelhiveryCsv(delhiverySeptemberPath, "Sep'26");
const delhiveryOctoberStats = loadDelhiveryCsv(delhiveryOctoberPath, "Oct'26");
const dOctTotal = delhiveryOctoberStats.total;
const dOctComponentTotal = delhiveryOctoberStats.componentTotal;

function aggregateDailySheet(sheet, monthLabel, carrier, sourceFile, sourceSheet, excludedCells = null) {
  const ref = XLSX.utils.decode_range(sheet["!ref"] ?? "A1:A1");
  const dateColumns = [];
  for (let c = ref.s.c; c <= Math.min(ref.e.c, 110); c++) {
    const head = sheet[XLSX.utils.encode_cell({ r: 0, c })]?.v;
    if (dateSerialIn2026(head)) dateColumns.push(c);
  }
  if (!dateColumns.length) throw new Error(`No daily date columns found in ${sourceSheet}.`);
  const byClient = new Map();
  let grandTotal = 0;
  let dailyCells = 0;
  for (const c of dateColumns) {
    for (let r = 1; r <= ref.e.r; r++) {
      if (excludedCells?.(r, c)) continue;
      const name = String(sheet[XLSX.utils.encode_cell({ r, c })]?.v ?? "").trim();
      if (!name) continue;
      const volumeCell = sheet[XLSX.utils.encode_cell({ r, c: c + 1 })]?.v;
      const volume = safeNumber(volumeCell);
      if (/^grand\s*total$/i.test(name)) {
        grandTotal += volume;
        continue;
      }
      if (!byClient.has(name)) byClient.set(name, { shipments: 0, count: 0 });
      const item = byClient.get(name);
      item.shipments += volume;
      item.count++;
      dailyCells++;
    }
  }
  for (const [name, value] of byClient) {
    addRawInput({
      month: monthLabel,
      carrier,
      name,
      sourceCategory: xpressCategoryByKey.get(clientKey(name, carrier)) ?? "",
      sourceGroup: [...(xpressClientGroupsByKey.get(clientKey(name, carrier)) ?? [])].join("; "),
      shipments: value.shipments,
      sourceFile,
      sourceSheet,
      sourceLocation: `${value.count} named daily entries`,
      sourceCount: value.count,
      note: "",
    });
  }
  return {
    shipments: [...byClient.values()].reduce((total, x) => total + x.shipments, 0),
    sourceGrandTotal: grandTotal,
    clientCount: byClient.size,
    dailyCells,
    dateCount: dateColumns.length,
  };
}

const xOctBook = XLSX.readFile(xpressOctoberPath, { cellDates: false });
const xDailyTotals = new Map();
for (const month of months) {
  const isOctober = month.label === "Oct'26";
  const isSeptember = month.label === "Sep'26";
  const book = isOctober ? xOctBook : isSeptember ? xSepBook : xBook;
  const sourceFile = path.basename(isOctober ? xpressOctoberPath : isSeptember ? xpressSeptemberPath : xpressHistoryPath);
  const fwName = month.xFW;
  const rvpName = month.xRVP;
  const fwSheet = book.Sheets[fwName];
  const rvpSheet = book.Sheets[rvpName];
  if (!fwSheet || !rvpSheet) throw new Error(`XpressBees ${month.label} FW/RVP source tabs are incomplete.`);
  const fw = aggregateDailySheet(fwSheet, month.label, "XpressBees", sourceFile, fwName);
  const exclusion = month.label === "Sep'26"
    ? (r, c) => c === 12 && r >= 53 && r <= 71
    : null;
  const rvp = aggregateDailySheet(rvpSheet, month.label, "XpressBees", sourceFile, rvpName, exclusion);
  const total = fw.shipments + rvp.shipments;
  const reference = rollupTotal(month.label);
  if (total !== reference) {
    throw new Error(`XpressBees ${month.label} daily client totals (${total}) do not reconcile to Client Rollup (${reference}); FW=${fw.shipments}, RVP=${rvp.shipments}.`);
  }
  xDailyTotals.set(month.label, { fw, rvp, total, reference });
  sourceTotals.set(`XpressBees|${month.label}`, {
    reference,
    basis: `Client Rollup ${month.label} Total`,
    note: month.label === "Sep'26"
      ? "Reconfirmed against the user-provided September workbook cell-by-cell; duplicate RVP block M54:N72 excluded as marked in the historical workbook. Totals reconcile to Client Rollup."
      : "Daily FW + RVP client totals reconcile to the Client Rollup.",
  });
}

const rawRecords = [...rawBuckets.values()].sort((a, b) =>
  monthOrder.get(a.month) - monthOrder.get(b.month) ||
  a.carrier.localeCompare(b.carrier) ||
  a.key.localeCompare(b.key) ||
  a.name.localeCompare(b.name),
);
const recordsByMonthKeyCarrier = new Map();
const clientsByKey = new Map();
for (const record of rawRecords) {
  const monthKey = `${record.month}|${record.key}`;
  const refKey = `${record.month}|${record.key}|${record.carrier}`;
  if (!recordsByMonthKeyCarrier.has(refKey)) recordsByMonthKeyCarrier.set(refKey, []);
  recordsByMonthKeyCarrier.get(refKey).push(record);
  if (!clientsByKey.has(record.key)) {
    clientsByKey.set(record.key, {
      key: record.key,
      dNames: new Set(),
      xNames: new Set(),
      sourceCategories: new Set(),
      sourceGroups: new Set(),
      dObservedTotal: 0,
      xObservedTotal: 0,
    });
  }
  const client = clientsByKey.get(record.key);
  (record.carrier === "Delhivery" ? client.dNames : client.xNames).add(record.name);
  if (record.carrier === "Delhivery") client.dObservedTotal += record.shipments;
  else client.xObservedTotal += record.shipments;
  if (record.carrier === "XpressBees" && record.sourceCategory) client.sourceCategories.add(record.sourceCategory);
  if (record.carrier === "XpressBees" && record.sourceGroup) {
    for (const group of record.sourceGroup.split(";")) {
      if (group.trim()) client.sourceGroups.add(group.trim());
    }
  }
  if (!client.monthKeys) client.monthKeys = new Set();
  client.monthKeys.add(record.month);
  void monthKey;
}

const model = JSON.parse(fs.readFileSync(modelPath, "utf8"));
const xpressMonth = "2026-09";
const modelByKey = new Map();
for (const company of model.companies) {
  const series = company.series?.asp ?? {};
  const selectedMonth = Object.keys(series).filter((m) => m <= xpressMonth && safeNumber(series[m]) > 0).sort().pop();
  if (!selectedMonth) continue;
  const key = clientKey(company.name, "Model");
  modelByKey.set(key, {
    name: company.name,
    asp: safeNumber(series[selectedMonth]) * 1000,
    month: selectedMonth,
    source: "Logistics Demand_FY26.xlsx / Demand_Data ASP field; source unit INR '000 converted to INR.",
  });
}
const companyByName = new Map(model.companies.map((c) => [normalize(c.name), c]));
function sourceAsp(name) {
  const company = companyByName.get(normalize(name));
  if (!company) return 0;
  const monthsInSeries = Object.keys(company.series?.asp ?? {}).filter((m) => m <= xpressMonth && safeNumber(company.series.asp[m]) > 0).sort();
  const selectedMonth = monthsInSeries.pop();
  return selectedMonth ? safeNumber(company.series.asp[selectedMonth]) * 1000 : 0;
}
function median(values) {
  const sorted = values.filter((x) => Number.isFinite(x) && x > 0).sort((a, b) => a - b);
  if (!sorted.length) return 0;
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

const categoryPeers = {
  Fashion: ["Meesho", "Myntra", "Ajio", "Nykaa fashion", "Zara", "H&M", "Zivame", "Shoppers stop", "Bewakoof", "Limeroad", "Marks and spencer"],
  BPC: ["Nykaa BPC", "Other D2C BPC", "Purplle", "Other Traditional BPC", "Mamaearth", "Sephora", "MCaffeine", "Plum", "WoW Skin Science", "SUGAR", "Beardo"],
  Mobile: ["Mi.com", "Realme"],
  Appliances: ["Croma", "Reliance Digital"],
  "END & ED": ["Croma", "Realme", "Mi.com", "Reliance Digital"],
  "Home & Furniture": ["Pepperfry", "Urban Ladder", "Other D2C H&F"],
  "Baby Care": ["FirstCry", "Other Babycare"],
  BGM: ["Snapdeal", "Shopsy", "Amazon ex grocery", "Flipkart ex Grocery", "Tatacliq"],
  Others: ["Snapdeal", "Shopsy", "Amazon ex grocery", "Flipkart ex Grocery", "Tatacliq"],
};
const aspBase = [
  { category: "Fashion", subcategory: "Fashion", peers: categoryPeers.Fashion },
  { category: "BPC", subcategory: "BPC", peers: categoryPeers.BPC },
  { category: "Electronics", subcategory: "Mobile", peers: categoryPeers.Mobile },
  { category: "Electronics", subcategory: "Large & Small Appliances", peers: categoryPeers.Appliances },
  { category: "Electronics", subcategory: "END & ED", peers: categoryPeers["END & ED"] },
  { category: "Electronics", subcategory: "Electronics - Other / Review", peers: categoryPeers["END & ED"] },
  { category: "Home & Furniture", subcategory: "Home & Furniture", peers: categoryPeers["Home & Furniture"] },
  { category: "Baby Care", subcategory: "Baby Care", peers: categoryPeers["Baby Care"] },
  { category: "BGM", subcategory: "Books & General Merchandise", peers: categoryPeers.BGM },
  { category: "Others", subcategory: "General / Other", peers: categoryPeers.Others },
  { category: "Others", subcategory: "Unclassified", peers: categoryPeers.Others },
  { category: "Others", subcategory: "Health & Pharma", peers: categoryPeers.Others },
  { category: "Others", subcategory: "Logistics / Platform Account", peers: categoryPeers.Others },
];
const aspRows = aspBase.map((row) => {
  const values = row.peers.map(sourceAsp).filter((x) => x > 0);
  return {
    ...row,
    values,
    median: median(values),
    min: values.length ? Math.min(...values) : 0,
    max: values.length ? Math.max(...values) : 0,
    peerNames: row.peers.filter((name) => sourceAsp(name) > 0),
  };
});
const aspOverrides = [...modelByKey.entries()]
  .filter(([, value]) => value.asp > 0)
  .map(([key, value]) => ({ key, ...value }))
  .sort((a, b) => a.key.localeCompare(b.key));

const clients = [...clientsByKey.values()].map((client) => {
  const preferred = [...client.xNames][0] ?? [...client.dNames][0] ?? client.key;
  const displayName = displayNames.get(client.key) ?? cleanClientName(preferred);
  const sourceCategories = [...client.sourceCategories];
  const sourceCategory = sourceCategories.find((x) => x.toLowerCase() === "fashion" || x.toLowerCase() === "electronics")
    ?? sourceCategories.find((x) => ["other", "others"].includes(x.toLowerCase()))
    ?? "";
  const assigned = categoryFor(displayName, sourceCategory, client.key);
  const companyProfile = companyProfileFor(client.key, displayName);
  const clientType = clientTypeFor({ ...client, name: displayName, category: assigned.category });
  const aspOverride = modelByKey.get(client.key);
  const aspPeer = aspRows.find((r) => r.category === assigned.category && r.subcategory === assigned.subcategory);
  const aspValue = aspOverride?.asp ?? aspPeer?.median ?? 0;
  const aspSource = aspOverride
    ? `Client model override: ${aspOverride.name}, ${aspOverride.month}; source ASP INR '000 converted to INR.`
    : `Category median from positive company ASP values in Logistics Demand_FY26.xlsx through Sep'26; ${(aspPeer?.peerNames ?? []).join(", ") || "no peers"}.`;
  const observedCarrierTotal = client.dObservedTotal + client.xObservedTotal;
  const delhiveryShare = observedCarrierTotal > 0 ? 0.5 * client.dObservedTotal / observedCarrierTotal : 0.4;
  const xpressShare = observedCarrierTotal > 0 ? 0.5 * client.xObservedTotal / observedCarrierTotal : 0.1;
  const isHistoricalOther = client.key === "delhivery-other-accounts";
  return {
    ...client,
    name: displayName,
    dNames: [...client.dNames].sort(),
    xNames: [...client.xNames].sort(),
    sourceCategories,
    sourceCategory,
    ...assigned,
    companyProfile,
    ...clientType,
    sourceIds: [...new Set([...(assigned.sourceIds ?? []), ...companyProfile.sourceIds, "METH-CLIENT-TYPE"])],
    aspValue,
    aspSource,
    dObservedTotal: client.dObservedTotal,
    xObservedTotal: client.xObservedTotal,
    delhiveryShare,
    xpressShare,
    otherShare: 1 - delhiveryShare - xpressShare,
    shareBasis: observedCarrierTotal > 0
      ? "50% combined-carrier share split using this client's observed Jul-Oct Delhivery/XpressBees shipment mix; Others held at 50%. Scenario estimate, not an all-carrier denominator."
      : "No positive observed shipment; fall back to initial 40% / 10% / 50% prior.",
    note: isHistoricalOther
      ? "Delhivery September now uses the detailed DelhiV Sep 2026.csv client export."
      : assigned.note,
  };
}).sort((a, b) => a.name.localeCompare(b.name));
const clientByKey = new Map(clients.map((x) => [x.key, x]));

const wb = new ExcelJS.Workbook();
wb.creator = "Copilot";
wb.company = "Redseer";
wb.subject = "Formula-driven Delhivery and XpressBees client analysis, Jul-Oct 2026";
wb.title = "Delhivery and XpressBees Client Analysis — Jul-Oct 2026";
wb.created = new Date("2026-11-23T00:00:00Z");
wb.modified = new Date();
wb.calcProperties = { fullCalcOnLoad: true, forceFullCalc: true, calcMode: "auto" };

const rawSheet = wb.addWorksheet("Raw Client Inputs");
title(rawSheet, "Raw Client Inputs — Jul-Oct'26", "Monthly client-level source inputs. Delhivery Sep'26 uses all 40,713 detailed rows from DelhiV Sep 2026.csv. XpressBees Client Group labels are retained for D2C/Horizontal/Vertical/Others classification.", 11);
const rawHeaders = ["Month", "Logistics Player", "Source Client Name", "Client Key", "Source Account Category", "Shipments / Orders", "Source File", "Source Sheet", "Source Rows / Entries", "Input Notes", "Source Client Group"];
rawHeaders.forEach((v, i) => rawSheet.getCell(4, i + 1).value = v);
applyHeader(rawSheet, 4, 1, rawHeaders.length);
const rawDataStart = 5;
const rawRowRefs = new Map();
rawRecords.forEach((record, i) => {
  const row = rawDataStart + i;
  const values = [
    record.month, record.carrier, record.name, record.key, record.sourceCategory,
    record.shipments, record.sourceFile, record.sourceSheet, record.sourceLocation || record.sourceCount, record.note, record.sourceGroup,
  ];
  values.forEach((v, j) => rawSheet.getCell(row, j + 1).value = v);
  const refKey = `${record.month}|${record.key}|${record.carrier}`;
  if (!rawRowRefs.has(refKey)) rawRowRefs.set(refKey, []);
  rawRowRefs.get(refKey).push(row);
});
const rawLast = rawDataStart + rawRecords.length - 1;
[14, 22, 38, 28, 25, 20, 42, 30, 22, 75, 28].forEach((w, i) => rawSheet.getColumn(i + 1).width = w);
prepareDataSheet(rawSheet, 4, rawLast, rawHeaders.length, 2);
rawSheet.getColumn(6).numFmt = "#,##0";

const mapping = wb.addWorksheet("Client Mapping");
title(mapping, "Client Mapping, Categorisation & Share Assumptions", "Names are normalized consistently across carriers and months. Client-level Delhivery/XpressBees shares are formula-driven from each mapped client's observed Jul-Oct shipment mix. Client Type uses source Client Group labels where available; otherwise its basis is documented. Company facts and unresolved identities are cited/flagged.", 32);
const mapHeaders = ["Client Key", "Mapped Client Name", "Delhivery Source Names", "XpressBees Source Names", "Category", "Subcategory", "Mapping Confidence", "Category Method", "XpressBees Source Category", "Research Source IDs", "Research / Mapping Notes", "Months Present", "ASP Source / Assumption", "ASP (INR/order)", "Observed Delhivery Shipments Jul-Oct", "Observed XpressBees Shipments Jul-Oct", "Delhivery Share Assumption", "XpressBees Share Assumption", "Other Logistics Share", "Share Basis / Rationale", "Company Name", "Founded Year", "Company Size / Market Cap", "Parent Company / Acquired By", "Total Funding Raised to Date", "Funding Rounds", "Company Research Status", "Company Research Notes", "Company Source IDs", "Client Type", "Client Type Basis", "Source Client Groups"];
mapHeaders.forEach((v, i) => mapping.getCell(4, i + 1).value = v);
applyHeader(mapping, 4, 1, mapHeaders.length);
const mapRowByKey = new Map();
clients.forEach((client, i) => {
  const row = 5 + i;
  mapRowByKey.set(client.key, row);
  const values = [
    client.key, client.name, client.dNames.join("; "), client.xNames.join("; "), client.category,
    client.subcategory, client.confidence, client.method, client.sourceCategories.join("; "),
    (client.sourceIds ?? []).join("; "), client.note ?? "", [...(client.monthKeys ?? [])].sort((a, b) => monthOrder.get(a) - monthOrder.get(b)).join(", "),
    client.aspSource, client.aspValue, client.dObservedTotal, client.xObservedTotal,
    null, null, null, client.shareBasis,
    client.companyProfile.companyName, client.companyProfile.foundedYear, client.companyProfile.companySize,
    client.companyProfile.parentCompany, client.companyProfile.fundingRaised, client.companyProfile.fundingRounds,
    client.companyProfile.researchStatus, client.companyProfile.researchNotes, client.companyProfile.sourceIds.join("; "),
    client.clientType, client.clientTypeBasis, [...client.sourceGroups].sort().join("; "),
  ];
  values.forEach((v, j) => mapping.getCell(row, j + 1).value = v);
  setFormula(mapping.getCell(row, 17), `IFERROR(0.5*O${row}/(O${row}+P${row}),0.4)`, client.delhiveryShare, "0.0%");
  setFormula(mapping.getCell(row, 18), `IFERROR(0.5*P${row}/(O${row}+P${row}),0.1)`, client.xpressShare, "0.0%");
  setFormula(mapping.getCell(row, 19), `1-Q${row}-R${row}`, client.otherShare, "0.0%");
  if (String(client.confidence).toLowerCase().startsWith("low")) {
    mapping.getCell(row, 7).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightCopper } };
  }
  mapping.getCell(row, 14).numFmt = '"₹"#,##0.00';
});
[30, 34, 55, 55, 22, 34, 24, 34, 24, 18, 85, 24, 84, 20, 28, 28, 24, 24, 22, 100, 54, 18, 64, 54, 70, 32, 45, 95, 28, 20, 110, 30].forEach((w, i) => mapping.getColumn(i + 1).width = w);
prepareDataSheet(mapping, 4, 4 + clients.length, mapHeaders.length, 2);
const mapLast = 4 + clients.length;

const aspSheet = wb.addWorksheet("ASP Assumptions");
title(aspSheet, "ASP Assumptions — Existing Methodology", "Use the latest positive company ASP through Sep'26 from the supplied Logistics Demand model when a client-level match exists; otherwise use the median positive ASP of the assigned category/subcategory peers. These are ASP estimates, not verified client AOVs.", 16);
const aspHeaders = ["Category", "Subcategory", "Median ASP (INR)", "Peer Count", "Minimum ASP (INR)", "Maximum ASP (INR)", "Source", "Lookup Key", "Peer Companies", "Assumption / Limitation", "", "Client Key Override", "Client / Company", "ASP (INR)", "Source / Month", "Notes"];
aspHeaders.forEach((v, i) => aspSheet.getCell(4, i + 1).value = v);
applyHeader(aspSheet, 4, 1, aspHeaders.length);
aspRows.forEach((row, i) => {
  const r = 5 + i;
  const values = [
    row.category, row.subcategory, row.median, row.values.length, row.min, row.max,
    "Logistics Demand_FY26.xlsx / Demand_Data; INR '000 converted to INR.",
    `${row.category}|${row.subcategory}`, row.peerNames.join(", "),
    "Median of available positive model ASP values; category proxy, not a client-reported order value.",
  ];
  values.forEach((v, j) => aspSheet.getCell(r, j + 1).value = v);
  [3, 5, 6].forEach((c) => aspSheet.getCell(r, c).numFmt = '"₹"#,##0.00');
});
aspOverrides.forEach((row, i) => {
  const r = 5 + i;
  aspSheet.getCell(r, 12).value = row.key;
  aspSheet.getCell(r, 13).value = row.name;
  aspSheet.getCell(r, 14).value = row.asp;
  aspSheet.getCell(r, 15).value = `${row.source} ${row.month}`;
  aspSheet.getCell(r, 16).value = "Latest positive company ASP through Sep'26.";
  aspSheet.getCell(r, 14).numFmt = '"₹"#,##0.00';
});
[22, 34, 22, 14, 22, 22, 74, 40, 70, 72, 4, 32, 34, 22, 90, 50].forEach((w, i) => aspSheet.getColumn(i + 1).width = w);
prepareDataSheet(aspSheet, 4, 4 + Math.max(aspRows.length, aspOverrides.length), aspHeaders.length, 2, false);
for (let r = 5; r < 5 + aspRows.length; r++) {
  for (let c = 3; c <= 6; c++) aspSheet.getCell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightYellow } };
}

const eLogSheet = wb.addWorksheet("E-log Player Inputs");
title(
  eLogSheet,
  "E-log Player Monthly Inputs — Jul-Oct'26",
  "Source values are retained as reported. GMV is INR crore; ASP is INR/order. Player names are normalized only for matching carrier clients. A dash means the source workbook did not provide a numeric value.",
  8,
);
const eLogHeaders = ["Lookup Key", "Month", "E-log Player", "Gross GMV (INR Cr)", "ASP (INR/order)", "Source File", "Source Sheet", "Source Method"];
eLogHeaders.forEach((v, i) => eLogSheet.getCell(4, i + 1).value = v);
applyHeader(eLogSheet, 4, 1, eLogHeaders.length);
const eLogDataStart = 5;
eLogRecords.forEach((record, i) => {
  const row = eLogDataStart + i;
  const values = [
    `${record.month}|${record.playerKey}`,
    record.month,
    record.player,
    record.gmvCr,
    record.asp,
    record.sourceFile,
    record.sourceSheet,
    "Gross GMV and ASP copied from source rows 4 and 6; no values inferred.",
  ];
  values.forEach((value, j) => eLogSheet.getCell(row, j + 1).value = value);
  if (typeof record.gmvCr === "number") eLogSheet.getCell(row, 4).numFmt = "#,##0.000";
  if (typeof record.asp === "number") eLogSheet.getCell(row, 5).numFmt = '"₹"#,##0.00';
});
const eLogLast = eLogDataStart + eLogRecords.length - 1;
[30, 14, 30, 22, 22, 48, 30, 75].forEach((w, i) => eLogSheet.getColumn(i + 1).width = w);
prepareDataSheet(eLogSheet, 4, eLogLast, eLogHeaders.length, 2);

const shares = wb.addWorksheet("Share Assumptions");
title(shares, "Logistics Share Assumptions", "40% / 10% / 50% is the initial portfolio prior, not a flat client split. Each client's formula-driven Delhivery/XpressBees mix is based on that client's observed Jul-Oct shipment split; other logistics remains 50%.", 6);
const shareHeaders = ["Assumption", "Delhivery Share", "XpressBees Share", "Other Logistics Share", "Evidence / Rationale", "Notes"];
shareHeaders.forEach((v, i) => shares.getCell(4, i + 1).value = v);
applyHeader(shares, 4, 1, shareHeaders.length);
["Starting scenario", 0.4, 0.1, 0.5, "User-provided 40% / 10% / 50% split.", "Scenario allocation only; observed carrier shipment counts remain separately visible."].forEach((v, i) => shares.getCell(5, i + 1).value = v);
for (let c = 2; c <= 4; c++) {
  shares.getCell(5, c).numFmt = "0.0%";
  shares.getCell(5, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightYellow } };
}
["Applied client rule", null, null, null, "For a client with positive observed shipments: Delhivery share = 50% × client Delhivery shipments ÷ (client Delhivery + XpressBees shipments); XpressBees share = 50% × its observed shipments ÷ the same denominator; Other logistics = 50%.", "If a client has no positive observed shipments, use the initial 40% / 10% / 50% prior. This is a transparent scenario based on observed carrier mix, not independently verified all-carrier market share."].forEach((v, i) => shares.getCell(6, i + 1).value = v);
[26, 22, 22, 25, 90, 90].forEach((w, i) => shares.getColumn(i + 1).width = w);
prepareDataSheet(shares, 4, 6, shareHeaders.length, 1, false);
shares.getRow(6).height = 60;

const aspOverrideEnd = 4 + aspOverrides.length;
const aspBaseEnd = 4 + aspRows.length;
function aspFormula(keyCell, categoryCell, subcategoryCell) {
  return `IFERROR(VLOOKUP(${keyCell},'ASP Assumptions'!$L$5:$P$${aspOverrideEnd},3,FALSE),SUMIFS('ASP Assumptions'!$C$5:$C$${aspBaseEnd},'ASP Assumptions'!$A$5:$A$${aspBaseEnd},${categoryCell},'ASP Assumptions'!$B$5:$B$${aspBaseEnd},${subcategoryCell}))`;
}
function aspSourceFormula(keyCell, categoryCell, subcategoryCell) {
  return `IFERROR(VLOOKUP(${keyCell},'ASP Assumptions'!$L$5:$P$${aspOverrideEnd},4,FALSE),INDEX('ASP Assumptions'!$G$5:$G$${aspBaseEnd},MATCH(${categoryCell}&"|"&${subcategoryCell},'ASP Assumptions'!$H$5:$H$${aspBaseEnd},0)))`;
}

const monthlyHeaders = [
  "Month", "Client Name", "Category", "Subcategory", "Observed Delhivery Shipments",
  "Observed XpressBees Shipments", "Observed Combined Shipments", "Estimated Total Orders",
  "ASP (INR/order)", "Estimated Total GMV (INR)", "Delhivery Share", "Delhivery Allocated Shipments",
  "Delhivery GMV (INR)", "XpressBees Share", "XpressBees Allocated Shipments",
  "XpressBees GMV (INR)", "Other Logistics Share", "Other Logistics Allocated Shipments",
  "Other Logistics GMV (INR)", "Client Key", "ASP Source / Assumption",
  "Logistics Share Source / Assumption", "Mapping Confidence", "Research Notes / Rationale", "Client Type",
  "E-log Player", "E-log GMV (INR Cr)", "E-log ASP (INR/order)", "Total Items (GMV / ASP)",
  "E-log Source / Data Availability",
];
const monthly = wb.addWorksheet("Monthly Client Analysis");
title(monthly, "Monthly Client-Level Shipment & GMV Analysis — Jul-Oct'26", "Each client/month row includes shipments, formula-driven orders, ASP/GMV, carrier allocations and the client-type classification. Month order is Jul'26, Aug'26, Sep'26, Oct'26.", monthlyHeaders.length);
monthlyHeaders.forEach((v, i) => monthly.getCell(4, i + 1).value = v);
applyHeader(monthly, 4, 1, monthlyHeaders.length);
const monthlyMeta = [];
for (const month of months) {
  const monthKeys = new Set(rawRecords.filter((r) => r.month === month.label).map((r) => r.key));
  const records = [...monthKeys].map((key) => {
    const client = clientByKey.get(key);
    const eLogRecord = eLogRecordByMonthKey.get(`${month.label}|${eLogPlayerKey(key)}`) ?? null;
    const refsD = rawRowRefs.get(`${month.label}|${key}|Delhivery`) ?? [];
    const refsX = rawRowRefs.get(`${month.label}|${key}|XpressBees`) ?? [];
    const dObs = refsD.reduce((sum, row) => sum + rawRecords[row - rawDataStart].shipments, 0);
    const xObs = refsX.reduce((sum, row) => sum + rawRecords[row - rawDataStart].shipments, 0);
    const estimated = Math.max(
      dObs > 0 ? dObs / client.delhiveryShare : 0,
      xObs > 0 ? xObs / client.xpressShare : 0,
      dObs + xObs,
    );
    const sourceAsp = typeof eLogRecord?.asp === "number" && eLogRecord.asp > 0
      ? eLogRecord.asp
      : client.aspValue;
    return { month: month.label, key, client, refsD, refsX, dObs, xObs, combined: dObs + xObs, estimated, eLogRecord, sourceAsp };
  }).sort((a, b) => b.combined - a.combined || a.client.name.localeCompare(b.client.name));
  monthlyMeta.push(...records);
}
const monthlyStart = 5;
const monthlyRowByMonthKey = new Map();
const monthlyRowByKey = new Map();
const monthlyColumnWidths = [14, 38, 22, 36, 24, 25, 25, 24, 20, 25, 17, 26, 24, 17, 27, 24, 19, 30, 24, 34, 82, 90, 22, 85, 22, 30, 22, 22, 24, 75];
monthlyColumnWidths.forEach((w, i) => monthly.getColumn(i + 1).width = w);
monthlyMeta.forEach((data, i) => {
  const row = monthlyStart + i;
  const mapRow = mapRowByKey.get(data.key);
  const refsD = (rawRowRefs.get(`${data.month}|${data.key}|Delhivery`) ?? []).map((r) => `'Raw Client Inputs'!F${r}`);
  const refsX = (rawRowRefs.get(`${data.month}|${data.key}|XpressBees`) ?? []).map((r) => `'Raw Client Inputs'!F${r}`);
  const asp = data.sourceAsp;
  const eLogRecord = data.eLogRecord;
  const dAlloc = data.estimated * data.client.delhiveryShare;
  const xAlloc = data.estimated * data.client.xpressShare;
  const oAlloc = data.estimated * data.client.otherShare;
  const sourceLookupKey = `"${data.month}|${eLogPlayerKey(data.key)}"`;
  const eLogLookupRange = `'E-log Player Inputs'!$A$${eLogDataStart}:$H$${eLogLast}`;
  const eLogGmvFormula = `IFERROR(VLOOKUP(${sourceLookupKey},${eLogLookupRange},4,FALSE),"-")`;
  const eLogAspFormula = `IFERROR(VLOOKUP(${sourceLookupKey},${eLogLookupRange},5,FALSE),"-")`;
  const monthAspFormula = `IF(AND(ISNUMBER(AB${row}),AB${row}>0),AB${row},${aspFormula(`T${row}`, `C${row}`, `D${row}`)})`;
  const actualELogGMV = typeof eLogRecord?.gmvCr === "number" ? eLogRecord.gmvCr : "-";
  const actualELogASP = typeof eLogRecord?.asp === "number" ? eLogRecord.asp : "-";
  const totalItems = typeof actualELogGMV === "number" && actualELogASP > 0
    ? actualELogGMV * 10_000_000 / actualELogASP
    : "-";
  const aspSource = typeof actualELogASP === "number" && actualELogASP > 0
    ? `E-log monthly source: ${eLogRecord.sourceFile} / ${eLogRecord.sourceSheet}, player "${eLogRecord.player}".`
    : eLogRecord
      ? `${data.client.aspSource} E-log source ${eLogRecord.sourceFile} / ${eLogRecord.sourceSheet} has no positive ASP for this player/month.`
      : data.client.aspSource;
  const cellValues = [
    data.month, data.client.name, data.client.category, data.client.subcategory,
  ];
  cellValues.forEach((v, j) => monthly.getCell(row, j + 1).value = v);
  setFormula(monthly.getCell(row, 5), sumFormula(refsD), data.dObs, "#,##0");
  setFormula(monthly.getCell(row, 6), sumFormula(refsX), data.xObs, "#,##0");
  setFormula(monthly.getCell(row, 7), `E${row}+F${row}`, data.combined, "#,##0");
  setFormula(monthly.getCell(row, 8), `IF(G${row}=0,0,MAX(IF(E${row}>0,E${row}/K${row},0),IF(F${row}>0,F${row}/N${row},0),G${row}))`, data.estimated, "#,##0");
  setFormula(monthly.getCell(row, 9), monthAspFormula, asp, '"₹"#,##0.00');
  setFormula(monthly.getCell(row, 10), `H${row}*I${row}`, data.estimated * asp, '"₹"#,##0');
  setFormula(monthly.getCell(row, 11), `'Client Mapping'!Q${mapRow}`, data.client.delhiveryShare, "0.0%");
  setFormula(monthly.getCell(row, 12), `H${row}*K${row}`, dAlloc, "#,##0");
  setFormula(monthly.getCell(row, 13), `L${row}*I${row}`, dAlloc * asp, '"₹"#,##0');
  setFormula(monthly.getCell(row, 14), `'Client Mapping'!R${mapRow}`, data.client.xpressShare, "0.0%");
  setFormula(monthly.getCell(row, 15), `H${row}*N${row}`, xAlloc, "#,##0");
  setFormula(monthly.getCell(row, 16), `O${row}*I${row}`, xAlloc * asp, '"₹"#,##0');
  setFormula(monthly.getCell(row, 17), `'Client Mapping'!$S${mapRow}`, data.client.otherShare, "0.0%");
  setFormula(monthly.getCell(row, 18), `H${row}*Q${row}`, oAlloc, "#,##0");
  setFormula(monthly.getCell(row, 19), `R${row}*I${row}`, oAlloc * asp, '"₹"#,##0');
  monthly.getCell(row, 20).value = data.key;
  monthly.getCell(row, 21).value = aspSource;
  monthly.getCell(row, 22).value = data.client.shareBasis;
  monthly.getCell(row, 23).value = data.client.confidence;
  monthly.getCell(row, 24).value = data.client.note ?? "";
  setFormula(monthly.getCell(row, 25), `'Client Mapping'!AD${mapRow}`, data.client.clientType);
  monthly.getCell(row, 26).value = eLogRecord?.player ?? "-";
  setFormula(monthly.getCell(row, 27), eLogGmvFormula, actualELogGMV, '#,##0.000;[Red]-#,##0.000;"-"');
  setFormula(monthly.getCell(row, 28), eLogAspFormula, actualELogASP, '"₹"#,##0.00');
  setFormula(
    monthly.getCell(row, 29),
    `IF(OR(NOT(ISNUMBER(AA${row})),NOT(ISNUMBER(AB${row})),AB${row}<=0),"-",AA${row}*10000000/AB${row})`,
    totalItems,
    "#,##0",
  );
  monthly.getCell(row, 30).value = eLogRecord
    ? `${eLogRecord.sourceFile} / ${eLogRecord.sourceSheet}; GMV INR Cr × 10,000,000 ÷ positive ASP.`
    : "No matched E-log player/month; source GMV, ASP and Total Items are -.";
  monthlyRowByMonthKey.set(`${data.month}|${data.key}`, row);
  if (!monthlyRowByKey.has(data.key)) monthlyRowByKey.set(data.key, []);
  monthlyRowByKey.get(data.key).push(row);
});
const monthlyLast = monthlyStart + monthlyMeta.length - 1;
prepareDataSheet(monthly, 4, monthlyLast, monthlyHeaders.length, 2);
monthly.getColumn(20).hidden = true;

const companyProfileHeaders = [
  "Company Name", "Founded Year", "Company Size / Market Cap", "Parent Company / Acquired By",
  "Total Funding Raised to Date", "Funding Rounds", "Company Research Status",
  "Company Research Notes", "Company Source IDs",
];
const cumulativeHeaders = [...monthlyHeaders, ...companyProfileHeaders];
const cumulative = wb.addWorksheet("Cumulative Client Analysis");
title(cumulative, "Cumulative Client-Level Shipment & GMV Analysis — Jul-Oct'26", "Cumulative orders, shipments and GMV are the sum of the four monthly client analyses. Client Type and company profile fields link to Client Mapping; unknown legal identities and unverified facts are explicitly marked.", cumulativeHeaders.length);
cumulativeHeaders.forEach((v, i) => cumulative.getCell(4, i + 1).value = v === "Month" ? "Period" : v);
applyHeader(cumulative, 4, 1, cumulativeHeaders.length);
cumulativeColumnWidths(monthlyColumnWidths, cumulative);
const cumulativeStatsByKey = new Map();
for (const record of monthlyMeta) {
  if (!cumulativeStatsByKey.has(record.key)) {
    cumulativeStatsByKey.set(record.key, {
      dObs: 0,
      xObs: 0,
      estimated: 0,
      gmv: 0,
      eLogGmvCr: 0,
      eLogGmvCount: 0,
      eLogGmvCrWithAsp: 0,
      totalItems: 0,
      totalItemsCount: 0,
    });
  }
  const stats = cumulativeStatsByKey.get(record.key);
  stats.dObs += record.dObs;
  stats.xObs += record.xObs;
  stats.estimated += record.estimated;
  stats.gmv += record.estimated * record.sourceAsp;
  if (typeof record.eLogRecord?.gmvCr === "number") {
    stats.eLogGmvCr += record.eLogRecord.gmvCr;
    stats.eLogGmvCount += 1;
  }
  if (typeof record.eLogRecord?.gmvCr === "number" && typeof record.eLogRecord?.asp === "number" && record.eLogRecord.asp > 0) {
    stats.eLogGmvCrWithAsp += record.eLogRecord.gmvCr;
    stats.totalItems += record.eLogRecord.gmvCr * 10_000_000 / record.eLogRecord.asp;
    stats.totalItemsCount += 1;
  }
}
const cumulativeMeta = [...clients].map((client) => {
  const stats = cumulativeStatsByKey.get(client.key) ?? {
    dObs: 0,
    xObs: 0,
    estimated: 0,
    gmv: 0,
    eLogGmvCr: 0,
    eLogGmvCount: 0,
    eLogGmvCrWithAsp: 0,
    totalItems: 0,
    totalItemsCount: 0,
  };
  return {
    client,
    rows: monthlyRowByKey.get(client.key) ?? [],
    dObs: stats.dObs,
    xObs: stats.xObs,
    combined: stats.dObs + stats.xObs,
    estimated: stats.estimated,
    gmv: stats.gmv,
    eLogGmvCr: stats.eLogGmvCount ? stats.eLogGmvCr : "-",
    eLogGmvCrWithAsp: stats.eLogGmvCrWithAsp,
    totalItems: stats.totalItemsCount ? stats.totalItems : "-",
  };
}).sort((a, b) => b.combined - a.combined || a.client.name.localeCompare(b.client.name));
const cumulativeStart = 5;
const cumulativeRowByKey = new Map();
cumulativeMeta.forEach((data, i) => {
  const row = cumulativeStart + i;
  const asp = data.estimated > 0 ? data.gmv / data.estimated : data.client.aspValue;
  const dAlloc = data.estimated * data.client.delhiveryShare;
  const xAlloc = data.estimated * data.client.xpressShare;
  const oAlloc = data.estimated * data.client.otherShare;
  cumulative.getCell(row, 1).value = "Jul-Oct'26 cumulative";
  cumulative.getCell(row, 2).value = data.client.name;
  cumulative.getCell(row, 3).value = data.client.category;
  cumulative.getCell(row, 4).value = data.client.subcategory;
  const refList = (col) => data.rows.map((r) => `'Monthly Client Analysis'!${col}${r}`);
  setFormula(cumulative.getCell(row, 5), sumFormula(refList("E")), data.dObs, "#,##0");
  setFormula(cumulative.getCell(row, 6), sumFormula(refList("F")), data.xObs, "#,##0");
  setFormula(cumulative.getCell(row, 7), `E${row}+F${row}`, data.combined, "#,##0");
  setFormula(cumulative.getCell(row, 8), sumFormula(refList("H")), data.estimated, "#,##0");
  setFormula(cumulative.getCell(row, 9), `IFERROR(J${row}/H${row},0)`, asp, '"₹"#,##0.00');
  setFormula(cumulative.getCell(row, 10), sumFormula(refList("J")), data.gmv, '"₹"#,##0');
  setFormula(cumulative.getCell(row, 11), `'Client Mapping'!Q${mapRowByKey.get(data.client.key)}`, data.client.delhiveryShare, "0.0%");
  setFormula(cumulative.getCell(row, 12), `H${row}*K${row}`, dAlloc, "#,##0");
  setFormula(cumulative.getCell(row, 13), `L${row}*I${row}`, dAlloc * asp, '"₹"#,##0');
  setFormula(cumulative.getCell(row, 14), `'Client Mapping'!R${mapRowByKey.get(data.client.key)}`, data.client.xpressShare, "0.0%");
  setFormula(cumulative.getCell(row, 15), `H${row}*N${row}`, xAlloc, "#,##0");
  setFormula(cumulative.getCell(row, 16), `O${row}*I${row}`, xAlloc * asp, '"₹"#,##0');
  setFormula(cumulative.getCell(row, 17), `'Client Mapping'!$S${mapRowByKey.get(data.client.key)}`, data.client.otherShare, "0.0%");
  setFormula(cumulative.getCell(row, 18), `H${row}*Q${row}`, oAlloc, "#,##0");
  setFormula(cumulative.getCell(row, 19), `R${row}*I${row}`, oAlloc * asp, '"₹"#,##0');
  cumulative.getCell(row, 20).value = data.client.key;
  cumulative.getCell(row, 21).value = data.client.aspSource;
  cumulative.getCell(row, 22).value = data.client.shareBasis;
  cumulative.getCell(row, 23).value = data.client.confidence;
  cumulative.getCell(row, 24).value = data.client.note ?? "";
  setFormula(cumulative.getCell(row, 25), `'Client Mapping'!AD${mapRowByKey.get(data.client.key)}`, data.client.clientType);
  const matchedPlayer = eLogRecords.find((record) => record.playerKey === eLogPlayerKey(data.client.key));
  cumulative.getCell(row, 21).value = matchedPlayer
    ? "Weighted Jul-Oct ASP from summed month-specific GMV / orders; positive E-log ASP takes precedence per month, with the existing method as fallback."
    : data.client.aspSource;
  cumulative.getCell(row, 26).value = matchedPlayer?.player ?? "-";
  const eLogKeyRange = `'Monthly Client Analysis'!$T$${monthlyStart}:$T$${monthlyLast}`;
  const eLogGmvRange = `'Monthly Client Analysis'!$AA$${monthlyStart}:$AA$${monthlyLast}`;
  const eLogAspRange = `'Monthly Client Analysis'!$AB$${monthlyStart}:$AB$${monthlyLast}`;
  const eLogItemsRange = `'Monthly Client Analysis'!$AC$${monthlyStart}:$AC$${monthlyLast}`;
  const eLogGmvFormula = `IF(COUNTIFS(${eLogKeyRange},T${row},${eLogGmvRange},">=0")>0,SUMIFS(${eLogGmvRange},${eLogKeyRange},T${row}),"-")`;
  const eLogAspFormula = `IFERROR(SUMIFS(${eLogGmvRange},${eLogKeyRange},T${row},${eLogAspRange},">0")*10000000/SUMIFS(${eLogItemsRange},${eLogKeyRange},T${row},${eLogAspRange},">0"),"-")`;
  const eLogItemsFormula = `IF(COUNTIFS(${eLogKeyRange},T${row},${eLogItemsRange},">=0")>0,SUMIFS(${eLogItemsRange},${eLogKeyRange},T${row}),"-")`;
  setFormula(cumulative.getCell(row, 27), eLogGmvFormula, data.eLogGmvCr, '#,##0.000;[Red]-#,##0.000;"-"');
  setFormula(
    cumulative.getCell(row, 28),
    eLogAspFormula,
    typeof data.totalItems === "number" && data.totalItems > 0
      ? data.eLogGmvCrWithAsp * 10_000_000 / data.totalItems
      : "-",
    '"₹"#,##0.00',
  );
  setFormula(cumulative.getCell(row, 29), eLogItemsFormula, data.totalItems, "#,##0");
  cumulative.getCell(row, 30).value = matchedPlayer
    ? "Jul-Oct E-log monthly source rows; see Monthly Client Analysis for source-by-month availability."
    : "No matched E-log player record; source GMV, ASP and Total Items are -.";
  const mapRow = mapRowByKey.get(data.client.key);
  const profile = data.client.companyProfile;
  const profileValues = [
    profile.companyName, profile.foundedYear, profile.companySize, profile.parentCompany,
    profile.fundingRaised, profile.fundingRounds, profile.researchStatus,
    profile.researchNotes, profile.sourceIds.join("; "),
  ];
  const profileMapColumns = ["U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC"];
  profileValues.forEach((value, i) => {
    const mapColumn = profileMapColumns[i];
    setFormula(cumulative.getCell(row, 31 + i), `'Client Mapping'!${mapColumn}${mapRow}`, value);
  });
  cumulativeRowByKey.set(data.client.key, row);
});
const cumulativeLast = cumulativeStart + cumulativeMeta.length - 1;
prepareDataSheet(cumulative, 4, cumulativeLast, cumulativeHeaders.length, 2);
cumulative.getColumn(20).hidden = true;

function cumulativeColumnWidths(widths, ws) {
  widths.forEach((w, i) => ws.getColumn(i + 1).width = w);
  [54, 18, 64, 54, 70, 32, 45, 95, 28].forEach((w, i) => ws.getColumn(widths.length + 1 + i).width = w);
}

const categoryDefinitions = [
  ["Category total", "Fashion", "All Fashion"],
  ["Category total", "BPC", "All BPC"],
  ["Category total", "Electronics", "All Electronics"],
  ["Subcategory", "Electronics", "Mobile"],
  ["Subcategory", "Electronics", "END & ED"],
  ["Subcategory", "Electronics", "Large & Small Appliances"],
  ["Subcategory", "Electronics", "Electronics - Other / Review"],
  ["Category total", "Home & Furniture", "All Home & Furniture"],
  ["Category total", "Baby Care", "All Baby Care"],
  ["Category total", "BGM", "All BGM"],
  ["Category total", "Others", "All Others"],
];
const categoryFixed = new Set(categoryDefinitions.map((x) => `${x[1]}|${x[2]}`));
for (const client of clients) {
  const k = `${client.category}|${client.subcategory}`;
  if (!categoryFixed.has(k) && !categoryDefinitions.some((x) => x[0] !== "Category total" && `${x[1]}|${x[2]}` === k)) {
    categoryDefinitions.push(["Subcategory", client.category, client.subcategory]);
    categoryFixed.add(k);
  }
}
const categoryHeaders = [
  "Month / Period", "Aggregation Level", "Category", "Subcategory", "Estimated Total Orders",
  "Weighted ASP (INR/order)", "Total GMV (INR)", "Delhivery Allocated Shipments",
  "Delhivery GMV (INR)", "Delhivery Share", "XpressBees Allocated Shipments",
  "XpressBees GMV (INR)", "XpressBees Share", "Other Allocated Shipments",
  "Other GMV (INR)", "Other Share", "Observed Delhivery Shipments", "Observed XpressBees Shipments",
];
function categoryCached(sourceRows, category, subcategory, total) {
  const rows = sourceRows.filter((x) => {
    const client = x.client ?? x;
    return client.category === category && (total || client.subcategory === subcategory);
  });
  return rows.reduce((acc, x) => {
    const client = x.client ?? x;
    const asp = x.sourceAsp ?? (x.estimated > 0 && typeof x.gmv === "number" ? x.gmv / x.estimated : client.aspValue);
    acc.orders += x.estimated;
    acc.gmv += x.estimated * asp;
    acc.d += x.estimated * client.delhiveryShare;
    acc.dg += x.estimated * client.delhiveryShare * asp;
    acc.x += x.estimated * client.xpressShare;
    acc.xg += x.estimated * client.xpressShare * asp;
    acc.o += x.estimated * client.otherShare;
    acc.og += x.estimated * client.otherShare * asp;
    acc.od += x.dObs;
    acc.ox += x.xObs;
    return acc;
  }, { orders: 0, gmv: 0, d: 0, dg: 0, x: 0, xg: 0, o: 0, og: 0, od: 0, ox: 0 });
}
function addCategorySheet(sheetName, sourceSheet, sourceRows, periodMode) {
  const ws = wb.addWorksheet(sheetName);
  title(ws, periodMode === "monthly" ? "Monthly Category & Subcategory Analysis — Jul-Oct'26" : "Cumulative Category & Subcategory Analysis — Jul-Oct'26", "Formula-driven from the corresponding client analysis. Weighted ASP = estimated GMV ÷ estimated total orders. Carrier shipments and GMV are scenario allocations; observed Delhivery and XpressBees shipments remain separately visible.", categoryHeaders.length);
  categoryHeaders.forEach((v, i) => ws.getCell(4, i + 1).value = v);
  applyHeader(ws, 4, 1, categoryHeaders.length);
  const monthsToWrite = periodMode === "monthly" ? months.map((x) => x.label) : ["Jul-Oct'26 cumulative"];
  const start = 5;
  const analysisLast = sourceSheet === monthly ? monthlyLast : cumulativeLast;
  let row = start;
  for (const period of monthsToWrite) {
    const matchingMeta = sourceRows.filter((x) => periodMode === "monthly" ? x.month === period : true);
    for (const [level, cat, sub] of categoryDefinitions) {
      const r = row++;
      const isTotal = level === "Category total";
      const cached = categoryCached(matchingMeta, cat, sub, isTotal);
      ws.getCell(r, 1).value = period;
      ws.getCell(r, 2).value = level;
      ws.getCell(r, 3).value = cat;
      ws.getCell(r, 4).value = sub;
      const criteria = periodMode === "monthly" ? `,'${sourceSheet.name}'!$A$5:$A$${analysisLast},A${r}` : "";
      const categoryCriteria = `,'${sourceSheet.name}'!$C$5:$C$${analysisLast},C${r}`;
      const subCriteria = isTotal ? "" : `,'${sourceSheet.name}'!$D$5:$D$${analysisLast},D${r}`;
      const sumIf = (col) => `SUMIFS('${sourceSheet.name}'!$${col}$5:$${col}$${analysisLast}${criteria}${categoryCriteria}${subCriteria})`;
      setFormula(ws.getCell(r, 5), sumIf("H"), cached.orders, "#,##0");
      setFormula(ws.getCell(r, 6), `IFERROR(G${r}/E${r},0)`, cached.orders ? cached.gmv / cached.orders : 0, '"₹"#,##0.00');
      setFormula(ws.getCell(r, 7), sumIf("J"), cached.gmv, '"₹"#,##0');
      setFormula(ws.getCell(r, 8), sumIf("L"), cached.d, "#,##0");
      setFormula(ws.getCell(r, 9), sumIf("M"), cached.dg, '"₹"#,##0');
      setFormula(ws.getCell(r, 10), `IFERROR(H${r}/E${r},0)`, cached.orders ? cached.d / cached.orders : 0, "0.0%");
      setFormula(ws.getCell(r, 11), sumIf("O"), cached.x, "#,##0");
      setFormula(ws.getCell(r, 12), sumIf("P"), cached.xg, '"₹"#,##0');
      setFormula(ws.getCell(r, 13), `IFERROR(K${r}/E${r},0)`, cached.orders ? cached.x / cached.orders : 0, "0.0%");
      setFormula(ws.getCell(r, 14), sumIf("R"), cached.o, "#,##0");
      setFormula(ws.getCell(r, 15), sumIf("S"), cached.og, '"₹"#,##0');
      setFormula(ws.getCell(r, 16), `IFERROR(N${r}/E${r},0)`, cached.orders ? cached.o / cached.orders : 0, "0.0%");
      setFormula(ws.getCell(r, 17), sumIf("E"), cached.od, "#,##0");
      setFormula(ws.getCell(r, 18), sumIf("F"), cached.ox, "#,##0");
      if (isTotal) for (let c = 1; c <= categoryHeaders.length; c++) ws.getCell(r, c).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightGreen } };
    }
  }
  [18, 21, 22, 36, 23, 24, 24, 24, 22, 18, 26, 22, 18, 25, 22, 18, 26, 27].forEach((w, i) => ws.getColumn(i + 1).width = w);
  prepareDataSheet(ws, 4, row - 1, categoryHeaders.length, 2);
  return ws;
}
const monthlyCategory = addCategorySheet("Monthly Category Analysis", monthly, monthlyMeta, "monthly");
const cumulativeCategory = addCategorySheet("Cumulative Category Analysis", cumulative, cumulativeMeta, "cumulative");

const reconciliation = wb.addWorksheet("Source Reconciliation");
title(reconciliation, "Source Completeness & Reconciliation", "Month order is Jul'26 → Aug'26 → Sep'26 → Oct'26. Delhivery Sep'26 now reconciles at full client level against the 107,973,707 historical total.", 10);
const reconciliationHeaders = ["Month", "Carrier", "Source Client Rows", "Normalized Input Accounts", "Source Reference Total", "Normalized Input Total", "Variance", "Status", "Source Basis", "Data Notes"];
reconciliationHeaders.forEach((v, i) => reconciliation.getCell(4, i + 1).value = v);
applyHeader(reconciliation, 4, 1, reconciliationHeaders.length);
const reconciliationItems = [];
for (const month of months) {
  for (const carrier of ["Delhivery", "XpressBees"]) {
    const source = sourceTotals.get(`${carrier}|${month.label}`);
    const items = rawRecords.filter((x) => x.month === month.label && x.carrier === carrier);
    reconciliationItems.push({
      month: month.label,
      carrier,
      count: items.reduce((sum, x) => sum + x.sourceCount, 0),
      accounts: items.length,
      reference: source.reference,
      basis: source.basis,
      note: source.note,
    });
  }
}
reconciliationItems.forEach((item, i) => {
  const r = 5 + i;
  reconciliation.getCell(r, 1).value = item.month;
  reconciliation.getCell(r, 2).value = item.carrier;
  reconciliation.getCell(r, 3).value = item.count;
  reconciliation.getCell(r, 4).value = item.accounts;
  reconciliation.getCell(r, 5).value = item.reference;
  const inputFormula = `SUMIFS('Raw Client Inputs'!$F$${rawDataStart}:$F$${rawLast},'Raw Client Inputs'!$A$${rawDataStart}:$A$${rawLast},A${r},'Raw Client Inputs'!$B$${rawDataStart}:$B$${rawLast},B${r})`;
  const inputTotal = rawRecords.filter((x) => x.month === item.month && x.carrier === item.carrier).reduce((sum, x) => sum + x.shipments, 0);
  setFormula(reconciliation.getCell(r, 6), inputFormula, inputTotal, "#,##0");
  setFormula(reconciliation.getCell(r, 7), `F${r}-E${r}`, inputTotal - item.reference, "#,##0");
  setFormula(reconciliation.getCell(r, 8), `IF(G${r}=0,"MATCH","CHECK")`, inputTotal === item.reference ? "MATCH" : "CHECK");
  reconciliation.getCell(r, 9).value = item.basis;
  reconciliation.getCell(r, 10).value = item.note ?? "";
});
[14, 20, 22, 24, 24, 24, 16, 16, 38, 92].forEach((w, i) => reconciliation.getColumn(i + 1).width = w);
prepareDataSheet(reconciliation, 4, 4 + reconciliationItems.length, reconciliationHeaders.length, 2);
reconciliation.getRow(2).height = 60;
const reconNotesRow = 6 + reconciliationItems.length;
reconciliation.mergeCells(reconNotesRow, 1, reconNotesRow + 2, 10);
reconciliation.getCell(reconNotesRow, 1).value =
  `Source controls: Delhivery July (${delhiveryJulyStats.clientRows.toLocaleString()} client rows), August (${delhiveryAugustStats.clientRows.toLocaleString()} rows), September (${delhiverySeptemberStats.clientRows.toLocaleString()} rows) and October (${delhiveryOctoberStats.clientRows.toLocaleString()} rows) totals equal Delivered + DTO + RTO and match their historical monthly totals where available. XpressBees Jul-Oct daily client totals reconcile to Client Rollup totals. The XpressBees Sep RVP source's embedded note identifies M54:N72 as a duplicate Sep-6 block; those 1,719 shipments are excluded, as instructed by the source workbook.`;
reconciliation.getCell(reconNotesRow, 1).alignment = { wrapText: true, vertical: "top" };
reconciliation.getCell(reconNotesRow, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightCopper } };
reconciliation.getRow(reconNotesRow).height = 54;

const summary = wb.addWorksheet("Final Summary");
title(summary, "Delhivery + XpressBees Client Analysis — Jul-Oct'26", "Monthly tabs follow Jul'26 → Aug'26 → Sep'26 → Oct'26. Shipment counts are treated as orders. Delhivery Sep'26 now uses the full detailed client export; client type, GMV and carrier contributions are documented in the analysis tabs.", 7);
const summaryHeaders = ["Metric", "Jul'26", "Aug'26", "Sep'26", "Oct'26", "Jul-Oct'26", "Notes"];
summaryHeaders.forEach((v, i) => summary.getCell(4, i + 1).value = v);
applyHeader(summary, 4, 1, summaryHeaders.length);
const summaryMetrics = [
  ["Observed Delhivery shipments", "E", "#,##0", "Source client shipments; Sep'26 uses all 40,713 rows from the detailed DelhiV Sep 2026 export."],
  ["Observed XpressBees shipments", "F", "#,##0", "Source client shipments; October uses the newly provided daily FWD/RVP workbook."],
  ["Observed combined shipments", "G", "#,##0", "Sum of observed shipments across these two carriers; not de-duplicated consumer orders."],
  ["Estimated total orders", "H", "#,##0", "Per client/month: maximum of observed Delhivery ÷ its client-specific share, XpressBees ÷ its client-specific share, or combined observed shipments."],
  ["Estimated total GMV (INR)", "J", '"₹"#,##0', "Estimated total orders × ASP; category proxies are labeled in Client Mapping."],
  ["Delhivery allocated shipments", "L", "#,##0", "Client-specific share based on observed shipment mix."],
  ["Delhivery allocated GMV (INR)", "M", '"₹"#,##0', "Client-specific share based on observed client carrier mix; combined known-carrier share is held at 50%."],
  ["XpressBees allocated shipments", "O", "#,##0", "Client-specific share based on observed shipment mix."],
  ["XpressBees allocated GMV (INR)", "P", '"₹"#,##0', "Allocated shipments × client ASP."],
  ["Other logistics allocated shipments", "R", "#,##0", "Other logistics held at 50% of estimated total orders."],
  ["Other logistics allocated GMV (INR)", "S", '"₹"#,##0', "Allocated shipments × client ASP."],
];
const monthlyNumbers = new Map();
for (const month of months) {
  const records = monthlyMeta.filter((x) => x.month === month.label);
  monthlyNumbers.set(month.label, {
    E: records.reduce((s, x) => s + x.dObs, 0),
    F: records.reduce((s, x) => s + x.xObs, 0),
    G: records.reduce((s, x) => s + x.combined, 0),
    H: records.reduce((s, x) => s + x.estimated, 0),
    J: records.reduce((s, x) => s + x.estimated * x.client.aspValue, 0),
    L: records.reduce((s, x) => s + x.estimated * x.client.delhiveryShare, 0),
    M: records.reduce((s, x) => s + x.estimated * x.client.delhiveryShare * x.client.aspValue, 0),
    O: records.reduce((s, x) => s + x.estimated * x.client.xpressShare, 0),
    P: records.reduce((s, x) => s + x.estimated * x.client.xpressShare * x.client.aspValue, 0),
    R: records.reduce((s, x) => s + x.estimated * x.client.otherShare, 0),
    S: records.reduce((s, x) => s + x.estimated * x.client.otherShare * x.client.aspValue, 0),
  });
}
const cumulativeNumbers = cumulativeMeta.reduce((acc, x) => {
  acc.E += x.dObs; acc.F += x.xObs; acc.G += x.combined; acc.H += x.estimated;
  acc.J += x.estimated * x.client.aspValue;
  acc.L += x.estimated * x.client.delhiveryShare; acc.M += x.estimated * x.client.delhiveryShare * x.client.aspValue;
  acc.O += x.estimated * x.client.xpressShare; acc.P += x.estimated * x.client.xpressShare * x.client.aspValue;
  acc.R += x.estimated * x.client.otherShare; acc.S += x.estimated * x.client.otherShare * x.client.aspValue;
  return acc;
}, { E: 0, F: 0, G: 0, H: 0, J: 0, L: 0, M: 0, O: 0, P: 0, R: 0, S: 0 });
const monthColIndex = new Map(months.map((m, i) => [m.label, i + 2]));
summaryMetrics.forEach((metric, i) => {
  const r = 5 + i;
  summary.getCell(r, 1).value = metric[0];
  summary.getCell(r, 7).value = metric[3];
  for (const month of months) {
    const col = monthColIndex.get(month.label);
    const formula = `SUMIFS('Monthly Client Analysis'!$${metric[1]}$${monthlyStart}:$${metric[1]}$${monthlyLast},'Monthly Client Analysis'!$A$${monthlyStart}:$A$${monthlyLast},${summary.getCell(4, col).address})`;
    setFormula(summary.getCell(r, col), formula, monthlyNumbers.get(month.label)[metric[1]], metric[2]);
  }
  setFormula(summary.getCell(r, 6), `SUM('Cumulative Client Analysis'!$${metric[1]}$${cumulativeStart}:$${metric[1]}$${cumulativeLast})`, cumulativeNumbers[metric[1]], metric[2]);
});
const summaryNoteRow = 18;
summary.mergeCells(summaryNoteRow, 1, summaryNoteRow + 3, 7);
summary.getCell(summaryNoteRow, 1).value =
  `Coverage: full Delhivery CSV account data is included for July (${delhiveryJulyStats.clientRows.toLocaleString()} rows), August (${delhiveryAugustStats.clientRows.toLocaleString()} rows), September (${delhiverySeptemberStats.clientRows.toLocaleString()} rows) and October (${delhiveryOctoberStats.clientRows.toLocaleString()} rows); XpressBees July-October daily accounts are included. There are ${clients.length.toLocaleString()} normalized client keys across the four months. Delhivery September is fully replaced by the 40,713-row DelhiV Sep 2026 expert export. Delhivery/XpressBees splits vary by client using observed shipment mix, while Others remains 50%; this is a scenario, not independently validated total-market share. Low-confidence mappings and ASP proxies are marked in Client Mapping.`;
summary.getCell(summaryNoteRow, 1).alignment = { wrapText: true, vertical: "top" };
summary.getCell(summaryNoteRow, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightCopper } };
summary.getRow(summaryNoteRow).height = 55;
[42, 22, 22, 22, 22, 22, 90].forEach((w, i) => summary.getColumn(i + 1).width = w);
prepareDataSheet(summary, 4, 15, summaryHeaders.length, 1, false);

const sources = wb.addWorksheet("Research Sources");
title(sources, "Research Sources & Methodology", "Use client-level public identity sources only for category classification. Logistics shares are not altered without evidence that supports a client-specific all-carrier shipment denominator.", 5);
const sourceHeaders = ["Source ID", "Name", "URL", "Evidence / Use", "Accessed"];
sourceHeaders.forEach((v, i) => sources.getCell(4, i + 1).value = v);
applyHeader(sources, 4, 1, sourceHeaders.length);
researchSources.forEach((source, i) => {
  const r = 5 + i;
  sources.getCell(r, 1).value = source.id;
  sources.getCell(r, 2).value = source.name;
  addSourceLink(sources.getCell(r, 3), source.url);
  sources.getCell(r, 4).value = source.evidence;
  sources.getCell(r, 5).value = source.accessed;
});
[20, 46, 54, 100, 38].forEach((w, i) => sources.getColumn(i + 1).width = w);
prepareDataSheet(sources, 4, 4 + researchSources.length, sourceHeaders.length, 1, false);
const sourceNoteRow = 7 + researchSources.length;
sources.mergeCells(sourceNoteRow, 1, sourceNoteRow + 2, 5);
sources.getCell(sourceNoteRow, 1).value =
  "Client categorisation is based on official site evidence for researched high-volume accounts, source workbook classifications where meaningful, and transparent name/business inference for other records. E-log monthly player GMV/ASP is copied from the supplied Jul-Oct'26 workbook; where a matched positive ASP exists it overrides the previous model/category ASP for that month. Total Items = source GMV (INR Cr) × 10,000,000 ÷ source ASP; dash means source values are unavailable. Unmatched client ASPs remain model-derived or category medians, not audited client-reported order values. Carrier GMV contributions remain shipment-based scenario estimates.";
sources.getCell(sourceNoteRow, 1).alignment = { wrapText: true, vertical: "top" };
sources.getCell(sourceNoteRow, 1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: colors.lightCopper } };
sources.getRow(sourceNoteRow).height = 70;

await wb.xlsx.writeFile(outputPath);
console.log(JSON.stringify({
  outputPath,
  rawInputRows: rawRecords.length,
  eLogInputRows: eLogRecords.length,
  eLogMatchedClientMonthRows: monthlyMeta.filter((record) => record.eLogRecord !== null).length,
  eLogMatchedRowsWithUsableAsp: monthlyMeta.filter((record) => typeof record.eLogRecord?.asp === "number" && record.eLogRecord.asp > 0).length,
  eLogMonthOrder: months.map((month) => month.label),
  uniqueClientKeys: clients.length,
  monthlyAnalysisRows: monthlyMeta.length,
  cumulativeAnalysisRows: cumulativeMeta.length,
  xpressBeesMonthlyTotals: Object.fromEntries([...xDailyTotals].map(([month, x]) => [month, { total: x.total, fw: x.fw.shipments, rvp: x.rvp.shipments, accountRows: x.fw.clientCount + x.rvp.clientCount }])),
  delhiveryJulyStats,
  delhiveryAugustStats,
  delhiveryOctRows: delhiveryOctoberStats.clientRows,
  delhiveryOctTotal: dOctTotal,
  delhiveryOctComponentTotal: dOctComponentTotal,
  provisionalCategoryCount: clients.filter((x) => String(x.confidence).toLowerCase().startsWith("low")).length,
  cumulative: cumulativeNumbers,
}, null, 2));
