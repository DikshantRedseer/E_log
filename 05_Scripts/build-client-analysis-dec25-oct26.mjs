import ExcelJS from "exceljs";
import XLSX from "xlsx";
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

// project root = parent of 05_Scripts (works from any working directory)
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const IN = path.join(root, "01_Inputs");
const outputPath = process.env.OUT_PATH || path.join(root, "03_Outputs", "Client Level Analysis", "Delhivery_XpressBees_Client_Level_Analysis_Dec25-Oct26.xlsx");
const delhiveryHistoryPath = path.join(IN, "Delhivery", "Delhivery-Shipment Share (2).xlsx");
const xpressHistoryPath = path.join(IN, "XpressBees", "XpressBees_Shipment_Analysis_May-Sep26 (1).xlsx");
const xpressSeptemberPath = xpressHistoryPath;
const expertDir = path.join(IN, "Delhivery", "Raw Expert Data");
const xpressOctoberPath = path.join(IN, "XpressBees", "Monthly raw", "Oct'26", "October 1.xlsx");
const modelPath = path.join(root, "src", "data", "allplayers.json");
const eLogInputPath = path.join(IN, "Monthly Input - Elogistics data format", "Elogistics data format- Oct'26 (1).xlsx");

// Delhivery: Expert client exports Dec'25-Oct'26. XpressBees: daily client data exists only for Jul-Oct'26.
const months = [
  { label: "Dec'25", key: "2025-12", dFile: "Dec'25/dec.csv.xlsx" },
  { label: "Jan'26", key: "2026-01", dFile: "Jan'26/Delhivery_Jan'26.csv.xlsx" },
  { label: "Feb'26", key: "2026-02", dFile: "Feb'26/Feb Delhi (1).csv" },
  { label: "Mar'26", key: "2026-03", dFile: "Mar'26/Mar Delhi_ VF.xlsx" },
  { label: "Apr'26", key: "2026-04", dFile: "Apr'26/data (45).csv" },
  { label: "May'26", key: "2026-05", dFile: "May'26/may 26.csv" },
  { label: "Jun'26", key: "2026-06", dFile: "June'26/Jun Delhi 2026.csv" },
  { label: "Jul'26", key: "2026-07", dFile: "July'26/Delhivery July'26.csv", xFW: "July - FW Raw Data", xRVP: "July - RVP Raw Data" },
  { label: "Aug'26", key: "2026-08", dFile: "Aug'26/Delhi Aug 2026.csv", xFW: "August - FW Raw Data", xRVP: "August - RVP Raw Data" },
  { label: "Sep'26", key: "2026-09", dFile: "Sep'26/DelhiV Sep 2026.csv", xFW: "September - FW Raw Data", xRVP: "September - RVP Raw Data" },
  { label: "Oct'26", key: "2026-10", dFile: "Oct'26/DelhiV Oct 2026_.csv", xFW: "FWD", xRVP: "rvp" },
];
const xMonths = months.filter((m) => m.xFW);
const PERIOD_ALL = "Dec'25-Oct'26";
const LAKH = 100000;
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
    evidence: "Logistics Demand_FY26.xlsx / Demand_Data ASP series (INR '000, converted to INR) for Dec'25-Sep'26; Oct'26 from Elogistics data format- Oct'26 (All players- Oct'26 row 6; Flipkart / Amazon tabs row 74 'Total ex Grocery'). Applied month by month to the matching platform/brand only; all other clients use a month-wise category peer-median assumption.",
    accessed: "User-provided source workbook",
  },
  {
    id: "SRC-DH-EXPERT",
    name: "Delhivery Expert client exports Dec'25-Oct'26",
    url: "",
    evidence: "01_Inputs/Delhivery/Raw Expert Data: one client-level export per month (cl, cl_cat, Delivered, DTO, RTO, Total). Monthly totals equal Delivered + DTO + RTO and match the Delhivery-Shipment Share Data Analysis totals for every month where that file has one.",
    accessed: "User-provided expert data folder, 2026-11-26",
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

// ============================================================================
// v2 (2026-11-26): Delhivery Expert history Dec'25-Oct'26, month-wise ASP,
// every volume / GMV expressed in LAKH. Workbook is streamed to disk.
// ============================================================================

const monthByLabel = new Map(months.map((m) => [m.label, m]));
const expertFiles = months.map((m) => path.join(expertDir, m.dFile));
for (const file of [delhiveryHistoryPath, xpressHistoryPath, xpressOctoberPath, modelPath, eLogInputPath, ...expertFiles]) {
  if (!fs.existsSync(file)) throw new Error(`Required source file not found: ${file}`);
}

// ---------- Legacy Delhivery monthly totals (Delhivery-Shipment Share, Data Analysis) ----------
const normMonthLabel = (label) => String(label ?? "").trim()
  .replace(/^July/i, "Jul").replace(/^June/i, "Jun").replace(/^August/i, "Aug").replace(/^September/i, "Sep");
const dBook = XLSX.readFile(delhiveryHistoryPath, { cellDates: false });
const dGrid = XLSX.utils.sheet_to_json(dBook.Sheets["Data Analysis"], { header: 1, defval: null, raw: true });
const dTotalRow = dGrid.findIndex((row) => String(row?.[0] ?? "").trim().toLowerCase() === "total");
if (dTotalRow < 0) throw new Error("Delhivery historical Data Analysis Total row not found.");
const delhiveryLegacyTotals = new Map();
for (let c = 4; c <= 130; c += 8) {
  const label = normMonthLabel(dGrid[0]?.[c - 3]);
  const value = safeNumber(dGrid[dTotalRow]?.[c]);
  if (label && value > 0) delhiveryLegacyTotals.set(label, value);
}

// ---------- XpressBees rollup (categories, client groups, reconciliation totals) ----------
const xBook = XLSX.readFile(xpressHistoryPath, { cellDates: false });
const xRollupGrid = XLSX.utils.sheet_to_json(xBook.Sheets["Client Rollup"], { header: 1, defval: null, raw: true });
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
  const col = xRollupHeader.indexOf(`${monthLabel} Total`);
  if (col < 0) throw new Error(`XpressBees Client Rollup column not found: ${monthLabel} Total`);
  return xRollupGrid.slice(5).reduce((total, row) => total + safeNumber(row?.[col]), 0);
}

// ---------- Raw inputs ----------
const rawBuckets = new Map();
function addRawInput(record) {
  const cleanName = String(record.name ?? "").trim();
  if (!cleanName) return;
  const key = clientKey(cleanName, record.carrier);
  const bucketKey = [record.month, record.carrier, cleanName.replace(/\s+/g, " "), record.sourceFile, record.sourceSheet].join("|");
  if (!rawBuckets.has(bucketKey)) {
    rawBuckets.set(bucketKey, {
      month: record.month, carrier: record.carrier, name: cleanName, key,
      sourceCategory: String(record.sourceCategory ?? "").trim(),
      sourceGroup: String(record.sourceGroup ?? "").trim(),
      shipments: 0, sourceFile: record.sourceFile, sourceSheet: record.sourceSheet,
      sourceLocation: record.sourceLocation ?? "", sourceCount: 0, note: record.note ?? "",
    });
  }
  const entry = rawBuckets.get(bucketKey);
  entry.shipments += safeNumber(record.shipments);
  entry.sourceCount += safeNumber(record.sourceCount ?? 1);
}

const sourceTotals = new Map();
const delhiveryStats = new Map();
function loadDelhiveryExpert(month) {
  const filePath = path.join(expertDir, month.dFile);
  const book = XLSX.readFile(filePath, { cellDates: false });
  const grid = XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, defval: null, raw: true });
  const headers = (grid[0] ?? []).map((x) => String(x ?? "").trim());
  const col = (name) => {
    const index = headers.indexOf(name);
    if (index < 0) throw new Error(`Delhivery ${month.label} Expert column not found: ${name}`);
    return index;
  };
  const nameCol = col("cl"), groupCol = col("cl_cat"), deliveredCol = col("Delivered"), dtoCol = col("DTO"), rtoCol = col("RTO"), totalCol = col("Total");
  let total = 0, delivered = 0, dto = 0, rto = 0, clientRows = 0, skippedTotalRows = 0;
  for (let r = 1; r < grid.length; r++) {
    const row = grid[r] ?? [];
    const name = String(row[nameCol] ?? "").trim();
    if (!name) {
      if (safeNumber(row[totalCol]) > 0) skippedTotalRows++; // pivot / grand-total line without a client name
      continue;
    }
    const d = safeNumber(row[deliveredCol]), t = safeNumber(row[dtoCol]), o = safeNumber(row[rtoCol]);
    const shipments = safeNumber(row[totalCol]);
    if (shipments !== d + t + o) throw new Error(`Delhivery ${month.label} row ${r + 1}: Total differs from Delivered + DTO + RTO.`);
    total += shipments; delivered += d; dto += t; rto += o; clientRows++;
    addRawInput({
      month: month.label, carrier: "Delhivery", name, sourceCategory: String(row[groupCol] ?? "").trim(),
      shipments, sourceFile: `Raw Expert Data/${month.dFile}`, sourceSheet: book.SheetNames[0], sourceLocation: `Row ${r + 1}`,
    });
  }
  const legacy = delhiveryLegacyTotals.get(month.label) ?? null;
  const stats = { total, delivered, dto, rto, clientRows, skippedTotalRows, legacy, file: month.dFile };
  delhiveryStats.set(month.label, stats);
  sourceTotals.set(`Delhivery|${month.label}`, {
    reference: total,
    legacy,
    basis: "Delhivery Expert export: Delivered + DTO + RTO (all cl_cat)",
    note: `${clientRows.toLocaleString("en-IN")} client rows in ${month.dFile}.` +
      (skippedTotalRows ? ` ${skippedTotalRows} grand-total line(s) without a client name excluded.` : "") +
      (legacy == null ? " No Data Analysis total available for comparison." : legacy === total ? " Matches Delhivery-Shipment Share Data Analysis total." : ` DIFFERS from Data Analysis total ${legacy.toLocaleString("en-IN")}.`),
  });
}
for (const month of months) loadDelhiveryExpert(month);

function dateSerialInRange(value) {
  return typeof value === "number" && value >= 46204 && value <= 46326;
}
function aggregateDailySheet(sheet, monthLabel, carrier, sourceFile, sourceSheet, excludedCells = null) {
  const ref = XLSX.utils.decode_range(sheet["!ref"] ?? "A1:A1");
  const dateColumns = [];
  for (let c = ref.s.c; c <= Math.min(ref.e.c, 110); c++) {
    if (dateSerialInRange(sheet[XLSX.utils.encode_cell({ r: 0, c })]?.v)) dateColumns.push(c);
  }
  if (!dateColumns.length) throw new Error(`No daily date columns found in ${sourceSheet}.`);
  const byClient = new Map();
  for (const c of dateColumns) {
    for (let r = 1; r <= ref.e.r; r++) {
      if (excludedCells?.(r, c)) continue;
      const name = String(sheet[XLSX.utils.encode_cell({ r, c })]?.v ?? "").trim();
      if (!name || /^grand\s*total$/i.test(name)) continue;
      const volume = safeNumber(sheet[XLSX.utils.encode_cell({ r, c: c + 1 })]?.v);
      if (!byClient.has(name)) byClient.set(name, { shipments: 0, count: 0 });
      const item = byClient.get(name);
      item.shipments += volume;
      item.count++;
    }
  }
  for (const [name, value] of byClient) {
    addRawInput({
      month: monthLabel, carrier, name,
      sourceCategory: xpressCategoryByKey.get(clientKey(name, carrier)) ?? "",
      sourceGroup: [...(xpressClientGroupsByKey.get(clientKey(name, carrier)) ?? [])].join("; "),
      shipments: value.shipments, sourceFile, sourceSheet,
      sourceLocation: `${value.count} named daily entries`, sourceCount: value.count,
    });
  }
  return { shipments: [...byClient.values()].reduce((t, x) => t + x.shipments, 0), clientCount: byClient.size };
}
const xOctBook = XLSX.readFile(xpressOctoberPath, { cellDates: false });
const xDailyTotals = new Map();
for (const month of xMonths) {
  const isOctober = month.label === "Oct'26";
  const book = isOctober ? xOctBook : xBook;
  const sourceFile = path.basename(isOctober ? xpressOctoberPath : xpressHistoryPath);
  const fwSheet = book.Sheets[month.xFW];
  const rvpSheet = book.Sheets[month.xRVP];
  if (!fwSheet || !rvpSheet) throw new Error(`XpressBees ${month.label} FW/RVP source tabs are incomplete.`);
  const fw = aggregateDailySheet(fwSheet, month.label, "XpressBees", sourceFile, month.xFW);
  const exclusion = month.label === "Sep'26" ? (r, c) => c === 12 && r >= 53 && r <= 71 : null;
  const rvp = aggregateDailySheet(rvpSheet, month.label, "XpressBees", sourceFile, month.xRVP, exclusion);
  const total = fw.shipments + rvp.shipments;
  const reference = rollupTotal(month.label);
  if (total !== reference) throw new Error(`XpressBees ${month.label} daily totals (${total}) do not reconcile to Client Rollup (${reference}).`);
  xDailyTotals.set(month.label, { fw, rvp, total });
  sourceTotals.set(`XpressBees|${month.label}`, {
    reference, legacy: null, basis: `Client Rollup ${month.label} Total (FW + RVP)`,
    note: month.label === "Sep'26"
      ? "Duplicate RVP block M54:N72 excluded as marked in the source workbook; reconciles to Client Rollup."
      : "Daily FW + RVP client totals reconcile to the Client Rollup.",
  });
}

const rawRecords = [...rawBuckets.values()].sort((a, b) =>
  monthOrder.get(a.month) - monthOrder.get(b.month) || a.carrier.localeCompare(b.carrier) ||
  a.key.localeCompare(b.key) || a.name.localeCompare(b.name));
const overlapMonths = new Set(xMonths.map((m) => m.label)); // months where both carriers have client data
const clientsByKey = new Map();
for (const record of rawRecords) {
  if (!clientsByKey.has(record.key)) {
    clientsByKey.set(record.key, {
      key: record.key, dNames: new Set(), xNames: new Set(), sourceCategories: new Set(), sourceGroups: new Set(),
      dObsOverlap: 0, xObsOverlap: 0, dObsPre: 0, dObsAll: 0, monthKeys: new Set(), dCats: new Set(),
    });
  }
  const client = clientsByKey.get(record.key);
  client.monthKeys.add(record.month);
  if (record.carrier === "Delhivery") {
    client.dNames.add(record.name);
    if (record.sourceCategory) client.dCats.add(record.sourceCategory);
    client.dObsAll += record.shipments;
    if (overlapMonths.has(record.month)) client.dObsOverlap += record.shipments; else client.dObsPre += record.shipments;
  } else {
    client.xNames.add(record.name);
    client.xObsOverlap += record.shipments;
    if (record.sourceCategory) client.sourceCategories.add(record.sourceCategory);
    for (const group of record.sourceGroup.split(";")) if (group.trim()) client.sourceGroups.add(group.trim());
  }
}

// ---------- Month-wise ASP ----------
const model = JSON.parse(fs.readFileSync(modelPath, "utf8"));
const companyByName = new Map(model.companies.map((c) => [normalize(c.name), c]));
const eLogBook = XLSX.readFile(eLogInputPath, { cellDates: false });
const octAsp = new Map(); // normalized player name -> { asp, gmvCr, where }
{
  const ws = eLogBook.Sheets["All players- Oct'26"];
  if (!ws) throw new Error("E-log Oct'26 sheet missing.");
  const grid = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: true, range: 0 });
  const pRow = grid.findIndex((r) => String(r?.[0] ?? "").trim() === "Players");
  const gRow = grid.findIndex((r) => String(r?.[0] ?? "").trim() === "Gross GMV");
  const aRow = grid.findIndex((r) => String(r?.[0] ?? "").trim() === "ASP");
  if (pRow < 0 || gRow < 0 || aRow < 0) throw new Error("E-log Oct'26 Players / Gross GMV / ASP rows not found.");
  for (let c = 2; c < (grid[pRow] ?? []).length; c++) {
    const player = String(grid[pRow][c] ?? "").trim();
    if (!player) continue;
    const asp = Number(grid[aRow]?.[c]);
    const gmv = Number(grid[gRow]?.[c]);
    octAsp.set(normalize(player), {
      asp: Number.isFinite(asp) && asp > 0 ? asp : 0,
      gmvCr: Number.isFinite(gmv) && gmv > 0 ? gmv : 0,
      where: `Elogistics data format- Oct'26 / All players- Oct'26, ${XLSX.utils.encode_cell({ r: aRow, c })}`,
    });
  }
  for (const [tab, player] of [["Flipkart", "Flipkart ex Grocery"], ["Amazon", "Amazon ex grocery"]]) {
    const tg = XLSX.utils.sheet_to_json(eLogBook.Sheets[tab], { header: 1, defval: null, raw: true });
    const hdr = tg.findIndex((r) => String(r?.[1] ?? "").trim() === "Category ASP (INR)");
    const col = (tg[hdr] ?? []).findIndex((v) => String(v ?? "").trim() === "Oct'26");
    const totalRow = tg.findIndex((r, i) => i > hdr && String(r?.[1] ?? "").trim() === "Total ex Grocery");
    const gmvRow = tg.findIndex((r) => String(r?.[1] ?? "").trim() === "Total ex Grocery");
    const asp = Number(tg[totalRow]?.[col]);
    if (hdr < 0 || col < 0 || !(asp > 0)) throw new Error(`Oct'26 ASP not found on E-log ${tab} tab.`);
    octAsp.set(normalize(player), {
      asp, gmvCr: Number(tg[gmvRow]?.[col]) || 0,
      where: `Elogistics data format- Oct'26 / ${tab} tab, Category ASP 'Total ex Grocery', ${XLSX.utils.encode_cell({ r: totalRow, c: col })}`,
    });
  }
}
function rawPlayerAsp(name, month) {
  const company = companyByName.get(normalize(name));
  if (month.key <= "2026-09") {
    const v = safeNumber(company?.series?.asp?.[month.key]) * 1000;
    return v > 0 ? { asp: v, src: `Logistics Demand_FY26 / Demand_Data ASP ${month.label}` } : null;
  }
  const o = octAsp.get(normalize(name));
  return o && o.asp > 0 ? { asp: o.asp, src: o.where } : null;
}
function rawPlayerGmv(name, month) {
  if (month.key <= "2026-09") return safeNumber(companyByName.get(normalize(name))?.series?.gmv?.[month.key]);
  return octAsp.get(normalize(name))?.gmvCr ?? 0;
}
// month-wise series with carry-forward of the latest positive value
const playerSeriesCache = new Map();
function playerSeries(name) {
  if (playerSeriesCache.has(name)) return playerSeriesCache.get(name);
  const company = companyByName.get(normalize(name));
  let last = null;
  if (company) { // seed from the latest positive value before the window
    const before = Object.keys(company.series?.asp ?? {}).filter((k) => k < months[0].key && safeNumber(company.series.asp[k]) > 0).sort().pop();
    if (before) last = { asp: company.series.asp[before] * 1000, from: before };
  }
  const series = months.map((m) => {
    const v = rawPlayerAsp(name, m);
    if (v) { last = { asp: v.asp, from: m.label }; return { asp: v.asp, carried: false, src: v.src }; }
    if (last) return { asp: last.asp, carried: true, src: `carried forward from ${last.from}` };
    return { asp: 0, carried: false, src: "no value" };
  });
  playerSeriesCache.set(name, series);
  return series;
}

// Players from our data folder whose actual ASP is applied to the matching carrier client
const excludedPlayerOverrides = new Set(["jiomartelectronics"]); // JioMart account on carriers is not electronics-only
const playerAspRows = [];
for (const company of model.companies) {
  const norm = normalize(company.name);
  if (norm.startsWith("other") || excludedPlayerOverrides.has(norm)) continue;
  const series = playerSeries(company.name);
  if (!series.some((x) => x.asp > 0 && !x.carried)) continue;
  playerAspRows.push({ key: clientKey(company.name, "Model"), player: company.name, series, basis: "Actual ASP of the player (Logistics Demand / E-log input)" });
}
{ // Nykaa account on carriers covers both BPC and Fashion: GMV-weighted blend of the two actual ASPs
  const bpc = playerSeries("Nykaa BPC"), fas = playerSeries("Nykaa fashion");
  const series = months.map((m, i) => {
    const g1 = rawPlayerGmv("Nykaa BPC", m), g2 = rawPlayerGmv("Nykaa fashion", m);
    const a1 = bpc[i].asp, a2 = fas[i].asp;
    const asp = g1 > 0 && g2 > 0 && a1 > 0 && a2 > 0 ? (g1 + g2) / (g1 / a1 + g2 / a2) : (a1 || a2);
    return { asp, carried: bpc[i].carried || fas[i].carried, src: "GMV-weighted blend of Nykaa BPC and Nykaa fashion actual ASP" };
  });
  playerAspRows.push({ key: "nykaa", player: "Nykaa (BPC + Fashion blend)", series, basis: "Actual ASP — GMV-weighted blend of Nykaa BPC and Nykaa fashion" });
}
const playerAspByKey = new Map(playerAspRows.map((r) => [r.key, r]));

// Assumed ASP for every other client: month-wise median of category peers (players in our data folder)
const categoryPeers = {
  Fashion: ["Meesho", "Myntra", "Ajio", "Nykaa fashion", "Zara", "H&M", "Zivame", "Shoppers stop", "Bewakoof", "Limeroad", "Marks and spencer"],
  BPC: ["Nykaa BPC", "Other D2C BPC", "Purplle", "Other Traditional BPC", "Mamaearth", "Sephora", "MCaffeine", "Plum", "WoW Skin Science", "SUGAR", "Beardo"],
  Mobile: ["Mi.com", "Realme"],
  "Large & Small Appliances": ["Croma", "Reliance Digital"],
  "END & ED": ["Croma", "Realme", "Mi.com", "Reliance Digital"],
  "Electronics - Other / Review": ["Croma", "Realme", "Mi.com", "Reliance Digital"],
  "Home & Furniture": ["Pepperfry", "Urban Ladder", "Other D2C H&F"],
  "Baby Care": ["FirstCry", "Other Babycare"],
  BGM: ["Snapdeal", "Shopsy", "Amazon ex grocery", "Flipkart ex Grocery", "Tatacliq"],
  Others: ["Snapdeal", "Shopsy", "Amazon ex grocery", "Flipkart ex Grocery", "Tatacliq"],
};
function median(values) {
  const s = values.filter((x) => Number.isFinite(x) && x > 0).sort((a, b) => a - b);
  if (!s.length) return 0;
  const mid = Math.floor(s.length / 2);
  return s.length % 2 ? s[mid] : (s[mid - 1] + s[mid]) / 2;
}
const categoryAspRows = new Map(); // "cat|sub" -> row
function categoryAspRow(category, subcategory) {
  const k = `${category}|${subcategory}`;
  if (categoryAspRows.has(k)) return categoryAspRows.get(k);
  const peers = categoryPeers[subcategory] ?? categoryPeers[category] ?? categoryPeers.Others;
  const series = months.map((m, i) => {
    const vals = peers.map((p) => playerSeries(p)[i].asp).filter((x) => x > 0);
    return { asp: median(vals), carried: false, n: vals.length };
  });
  const row = { key: k, category, subcategory, peers, series, basis: "Assumed — month-wise median ASP of category peers" };
  categoryAspRows.set(k, row);
  return row;
}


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

// ---------- Supply x Demand 2x2 (v2) month-wise carrier shares ----------
// Delhivery % and XpressBees % of each platform's shipments, from the v2 2x2 matrix (src/data/sxd_v2.json).
const sxd = JSON.parse(fs.readFileSync(path.join(root, "src", "data", "sxd_v2.json"), "utf8"));
const SEGMENTS = sxd.rows; // Meesho, Ajio, Nykaa Group, Flipkart, Shopsy, Myntra, Amazon, Others - ecom, D2C
const OTHERS_SEG = SEGMENTS.length - 1;
const SEG_OF_KEY = { meesho: 0, ajio: 1, nykaa: 2, "nykaa-fashion": 2, flipkart: 3, myntra: 5, amazon: 6 };
const sxdShare = (monthKey, seg) => {
  const x = sxd.months[monthKey];
  if (!x) throw new Error(`2x2 month missing: ${monthKey}`);
  const dm = x.demand[seg];
  return { d: dm > 0 ? x.amt.del[seg] / dm : 0, x: dm > 0 ? x.amt.xb[seg] / dm : 0 };
};
function shareFor(c, month) {
  const s = sxdShare(month.key, c.segment);
  if (c.segment !== OTHERS_SEG || c.ownMix == null) return { d: s.d, x: s.x };
  const tot = s.d + s.x;
  return { d: tot * c.ownMix, x: tot * (1 - c.ownMix) };
}

// ---------- Benchmark GMV (Redseer Benchmarks, 'Shipped GMV', overall, INR Cr) ----------
const bench = JSON.parse(fs.readFileSync(path.join(root, "src", "data", "benchmark_shipped_gmv.json"), "utf8"));
// our model player (actual-ASP row) -> benchmark player(s); a leading "-" subtracts (ex-grocery players)
const BENCH_OF_PLAYER = {
  "Flipkart ex Grocery": ["Flipkart", "-Flipkart Grocery"], "Amazon ex grocery": ["Amazon", "-Amazon Grocery"],
  "Nykaa (BPC + Fashion blend)": ["Nykaa Beauty"], "Nykaa fashion": ["Nykaa Fashion"],
  Meesho: ["Meesho"], Myntra: ["Myntra"], Ajio: ["Ajio"], FirstCry: ["FirstCry"], Purplle: ["Purplle"], Zara: ["Zara"], "H&M": ["H&M"],
  Pepperfry: ["Pepperfry"], Zivame: ["Zivame"], Mamaearth: ["Mamaearth"], Sephora: ["Sephora"], "Shoppers stop": ["Shoppers Stop"],
  Bewakoof: ["Bewakoof"], Limeroad: ["LimeRoad"], MCaffeine: ["mCaffeine"], "Urban Ladder": ["Urban Ladder"], "Marks and spencer": ["Marks & Spencer"],
  Plum: ["Plum"], SUGAR: ["Sugar"], Beardo: ["Beardo"], MAC: ["MAC"], Snapdeal: ["Snapdeal"], Tatacliq: ["Tatacliq"], Croma: ["Croma"],
  Realme: ["Realme"], Clovia: ["Clovia"], Shopsy: ["Shopsy"],
};
function benchGmv(client, month) {
  const parts = client.playerRow ? BENCH_OF_PLAYER[client.playerRow.player] : null;
  if (!parts) return null;
  const mi = bench.months.indexOf(month.key);
  if (mi < 0) return null;
  let v = 0;
  for (const p of parts) {
    const neg = p.startsWith("-");
    const series = bench.players[neg ? p.slice(1) : p];
    const x = series?.[mi];
    if (x == null) { if (neg) continue; return null; }
    v += neg ? -x : x;
  }
  return v;
}
function benchMetrics(client, month) {
  const parts = client.playerRow ? BENCH_OF_PLAYER[client.playerRow.player] : null;
  if (!parts) return null;
  const m = bench.metrics?.[parts[0]];
  const mi = bench.months.indexOf(month.key);
  if (!m || mi < 0) return null;
  const x = { orders: m.orders[mi], items: m.items[mi], basket: m.basket[mi], asp: m.asp[mi] };
  return [x.orders, x.items, x.basket, x.asp].every((v) => typeof v === "number" && v > 0) ? x : null;
}
const benchLabel = (client) => client.playerRow && BENCH_OF_PLAYER[client.playerRow.player]
  ? BENCH_OF_PLAYER[client.playerRow.player].map((p) => p.startsWith("-") ? `minus ${p.slice(1)}` : p).join(" ") : "";

// ---------- Clients ----------
const clients = [...clientsByKey.values()].map((client) => {
  const preferred = [...client.xNames][0] ?? [...client.dNames][0] ?? client.key;
  const displayName = displayNames.get(client.key) ?? cleanClientName(preferred);
  const sourceCategories = [...client.sourceCategories];
  const sourceCategory = sourceCategories.find((x) => x.toLowerCase() === "fashion" || x.toLowerCase() === "electronics")
    ?? sourceCategories.find((x) => ["other", "others"].includes(x.toLowerCase())) ?? "";
  const assigned = categoryFor(displayName, sourceCategory, client.key);
  const companyProfile = companyProfileFor(client.key, displayName);
  const clientType = clientTypeFor({ ...client, name: displayName, category: assigned.category });
  const playerRow = playerAspByKey.get(client.key) ?? null;
  const catRow = categoryAspRow(assigned.category, assigned.subcategory);
  const aspType = playerRow ? "Actual" : "Assumed";
  const aspSource = playerRow
    ? `Actual month-wise ASP of ${playerRow.player} (Logistics Demand_FY26 Dec'25-Sep'26; E-log Oct'26 input). See Monthly ASP.`
    : `Assumed month-wise ASP = median of ${assigned.category}/${assigned.subcategory} peers (${catRow.peers.join(", ")}). See Monthly ASP.`;
  const ov = client.dObsOverlap + client.xObsOverlap;
  const segment = SEG_OF_KEY[client.key] ?? OTHERS_SEG;
  const ownMix = ov > 0 ? client.dObsOverlap / ov : client.dObsPre > 0 ? 1 : null;
  const oct = shareFor({ segment, ownMix }, months[months.length - 1]);
  const delhiveryShare = oct.d, xpressShare = oct.x; // Oct'26 shown in Client Mapping; monthly rows use their own month
  return {
    segment, ownMix,
    ...client, name: displayName, dNames: [...client.dNames].sort(), xNames: [...client.xNames].sort(),
    sourceCategories, sourceCategory, ...assigned, companyProfile, ...clientType,
    sourceIds: [...new Set([...(assigned.sourceIds ?? []), ...companyProfile.sourceIds, "METH-CLIENT-TYPE"])],
    playerRow, catRow, aspType, aspSource,
    aspSeries: (playerRow ?? catRow).series,
    delhiveryShare, xpressShare, otherShare: 1 - delhiveryShare - xpressShare,
    shareBasis: segment !== OTHERS_SEG
      ? `Platform in the 2x2: month-wise Delhivery % and XpressBees % of ${SEGMENTS[segment]} from the Supply x Demand 2x2 (v2). See '2x2 Shares'.`
      : ov > 0
        ? "Other e-com / D2C row of the 2x2: Delhivery + XpressBees together = that month's row total (2x2 v2), split by this client's own Jul-Oct'26 Delhivery vs XpressBees mix."
        : client.dObsPre > 0
          ? "Other e-com / D2C row of the 2x2: client seen only in Delhivery Dec'25-Jun'26 (no XpressBees client data then), so the whole Delhivery + XpressBees row total is given to Delhivery."
          : "Other e-com / D2C row of the 2x2: no observed shipments to split, so the row's Delhivery % and XpressBees % are used as is.",
    note: assigned.note,
    dCats: client.dCats,
  };
}).sort((a, b) => a.name.localeCompare(b.name));
for (const c of clients) { const [bm, bmd] = businessModelFor(c); c.businessModel = bm; c.businessModelDetail = bmd; }
const clientByKey = new Map(clients.map((x) => [x.key, x]));

// ---------- Layout bookkeeping (row numbers needed for cross-sheet formulas) ----------
const rawDataStart = 5;
const rawRowRefs = new Map();
rawRecords.forEach((record, i) => {
  const refKey = `${record.month}|${record.key}|${record.carrier}`;
  if (!rawRowRefs.has(refKey)) rawRowRefs.set(refKey, []);
  rawRowRefs.get(refKey).push(rawDataStart + i);
});
const rawLast = rawDataStart + rawRecords.length - 1;
const mapRowByKey = new Map(clients.map((c, i) => [c.key, 5 + i]));
const mapLast = 4 + clients.length;

const aspSheetRows = [
  ...playerAspRows.sort((a, b) => a.player.localeCompare(b.player)).map((r) => ({ type: "Actual", ...r })),
  ...[...categoryAspRows.values()].sort((a, b) => a.key.localeCompare(b.key)).map((r) => ({ type: "Assumed", ...r })),
];
const aspFirst = 5, aspLastRow = 4 + aspSheetRows.length;
const aspMonthCol0 = 7; // G
const colLetter = (n) => { let s = ""; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
const aspMonthFirstL = colLetter(aspMonthCol0), aspMonthLastL = colLetter(aspMonthCol0 + months.length - 1);
const aspTable = `'Monthly ASP'!$${aspMonthFirstL}$${aspFirst}:$${aspMonthLastL}$${aspLastRow}`;
const aspKeys = `'Monthly ASP'!$B$${aspFirst}:$B$${aspLastRow}`;
const aspHdr = `'Monthly ASP'!$${aspMonthFirstL}$4:$${aspMonthLastL}$4`;
const monthAspFormula = (r) =>
  `IFERROR(INDEX(${aspTable},MATCH(U${r},${aspKeys},0),MATCH(A${r},${aspHdr},0)),INDEX(${aspTable},MATCH(C${r}&"|"&D${r},${aspKeys},0),MATCH(A${r},${aspHdr},0)))`;

const CR = 100; // orders (lakh) x ASP (INR) = INR lakh; / 100 = INR crore
const monthlyMeta = [];
for (const month of months) {
  const mi = monthOrder.get(month.label);
  const monthKeys = new Set(rawRecords.filter((r) => r.month === month.label).map((r) => r.key));
  const records = [...monthKeys].map((key) => {
    const client = clientByKey.get(key);
    const refsD = rawRowRefs.get(`${month.label}|${key}|Delhivery`) ?? [];
    const refsX = rawRowRefs.get(`${month.label}|${key}|XpressBees`) ?? [];
    const dObs = refsD.reduce((s, row) => s + rawRecords[row - rawDataStart].shipments, 0) / LAKH;
    const xObs = refsX.reduce((s, row) => s + rawRecords[row - rawDataStart].shipments, 0) / LAKH;
    const sh = shareFor(client, month);
    const hasX = !!month.xFW; // XpressBees client data exists only Jul-Oct'26
    const gross = hasX
      ? (sh.d + sh.x > 0 ? (dObs + xObs) / (sh.d + sh.x) : 0)
      : (sh.d > 0 ? dObs / sh.d : 0);
    const estimated = Math.max(gross, dObs + xObs);
    const aspPoint = client.aspSeries[mi];
    return { month: month.label, monthObj: month, hasX, key, client, refsD, refsX, dObs, xObs, combined: dObs + xObs, estimated,
      dS: sh.d, xS: sh.x, oS: 1 - sh.d - sh.x, asp: aspPoint.asp, aspCarried: aspPoint.carried,
      gmv: estimated * aspPoint.asp / CR, bench: benchGmv(client, month), bm: benchMetrics(client, month) };
  }).sort((a, b) => b.combined - a.combined || a.client.name.localeCompare(b.client.name));
  monthlyMeta.push(...records);
}
const monthlyStart = 5;
const monthlyLast = monthlyStart + monthlyMeta.length - 1;
const monthlyRowByKey = new Map();
monthlyMeta.forEach((d, i) => {
  if (!monthlyRowByKey.has(d.key)) monthlyRowByKey.set(d.key, []);
  monthlyRowByKey.get(d.key).push(monthlyStart + i);
});
const cumStats = new Map();
for (const r of monthlyMeta) {
  if (!cumStats.has(r.key)) cumStats.set(r.key, { dObs: 0, xObs: 0, estimated: 0, gmv: 0, dA: 0, xA: 0, oA: 0, dg: 0, xg: 0, og: 0 });
  const s = cumStats.get(r.key);
  s.dObs += r.dObs; s.xObs += r.xObs; s.estimated += r.estimated;
  s.gmv += r.gmv;
  s.dA += r.estimated * r.dS; s.xA += r.estimated * r.xS; s.oA += r.estimated * r.oS;
  s.dg += r.gmv * r.dS;
  s.xg += r.gmv * r.xS;
  s.og += r.gmv * r.oS;
}
const cumulativeMeta = clients.map((client) => {
  const s = cumStats.get(client.key) ?? { dObs: 0, xObs: 0, estimated: 0, gmv: 0, dA: 0, xA: 0, oA: 0, dg: 0, xg: 0, og: 0 };
  return { client, rows: monthlyRowByKey.get(client.key) ?? [], ...s, combined: s.dObs + s.xObs };
}).sort((a, b) => b.combined - a.combined || a.client.name.localeCompare(b.client.name));
const cumulativeStart = 5;
const cumulativeLast = cumulativeStart + cumulativeMeta.length - 1;

// ---------- Streaming workbook ----------
const wb = new ExcelJS.stream.xlsx.WorkbookWriter({ filename: outputPath, useStyles: true, useSharedStrings: true });
wb.creator = "Redseer";
wb.company = "Redseer";
wb.title = "Delhivery and XpressBees Client Analysis — Dec'25-Oct'26";
wb.created = new Date();
wb.calcProperties = { fullCalcOnLoad: true };

// House format (user's Monthly Client Analysis edits, 2026-12-01): plain numbers, no currency symbols, centred, no fills
const FMT = {
  lakh4: "#,##0",
  lakh2: "#,##0",
  obs: "#,##0.00", // observed Delhivery shipments (lakh)
  inr: "0",
  gmv: "0",
  pct: "0.0%",
  int: "#,##0",
};
const NUMW = 22.81640625;
const fill = (argb) => ({ type: "pattern", pattern: "solid", fgColor: { argb } });
/** num: 1-based numeric column numbers (width 22.82, the user's column gap); hidden: 1-based columns to hide */
function newSheet(name, { ySplit = 4, xSplit = 0, widths = [], num = [], hidden = [], zoom, widthsAfter = {} } = {}) {
  const ws = wb.addWorksheet(name, { views: [{ state: "frozen", ySplit, xSplit, ...(zoom ? { zoomScale: zoom } : {}) }] });
  widths.forEach((w, i) => ws.getColumn(i + 1).width = w);
  for (const c of num) ws.getColumn(c).width = NUMW;
  for (const c of hidden) ws.getColumn(c).hidden = true;
  for (const [c, w] of Object.entries(widthsAfter)) ws.getColumn(Number(c)).width = w;
  return ws;
}
const span = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i);
function putRow(ws, r, cells) { // cells: [value | {f, v, fmt, fill, bold}]
  const row = ws.getRow(r);
  cells.forEach((c, j) => {
    if (c === undefined) return;
    const cell = row.getCell(j + 1);
    if (c !== null && typeof c === "object" && !(c instanceof Date)) {
      cell.value = c.f !== undefined ? { formula: c.f, result: c.v } : c.v;
      if (c.fmt) cell.numFmt = c.fmt;
      if (c.bold) cell.font = { bold: true };
      if (c.wrap) cell.alignment = { wrapText: true, vertical: "top" };
      else if (c.fmt || typeof c.v === "number" || c.center) cell.alignment = { horizontal: "center" };
    } else {
      cell.value = c;
      if (typeof c === "number") cell.alignment = { horizontal: "center" };
    }
  });
  return row;
}
function headerRow(ws, headers) {
  headers.forEach((v, i) => ws.getCell(4, i + 1).value = v);
  applyHeader(ws, 4, 1, headers.length);
  ws.getRow(4).height = 45;
}
function filterTo(ws, lastRow, lastCol) {
  ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: Math.max(lastRow, 4), column: lastCol } };
}
const sumRefs = (refs) => refs.length ? `SUM(${refs.join(",")})` : "0";

// ---- 2x2 share cell references (sheet '2x2 Shares': Delhivery % rows 5-12, XpressBees % rows 16-23, month columns from B)
const SH = "'2x2 Shares'";
const shareCol = (mi) => colLetter(2 + mi);
const delRow = (seg) => 5 + seg, xbRow = (seg) => 16 + seg;
/** Formula for a client's Delhivery ("d") or XpressBees ("x") share in the month whose 2x2 Shares column is `col`. */
function shareF(kind, c, col, mixRef) {
  const seg = c.segment;
  if (seg !== OTHERS_SEG || c.ownMix == null) return `${SH}!$${col}$${kind === "d" ? delRow(seg) : xbRow(seg)}`;
  const tot = `(${SH}!$${col}$${delRow(seg)}+${SH}!$${col}$${xbRow(seg)})`;
  return kind === "d" ? `${tot}*${mixRef}` : `${tot}*(1-${mixRef})`;
}

// ---- Read Me
{
  const ws = newSheet("Read Me", { ySplit: 0, widths: [34, 120] });
  ws.mergeCells(1, 1, 1, 2);
  putRow(ws, 1, [{ v: "Delhivery + XpressBees Client-Level Analysis — Dec'25 to Oct'26" }]);
  ws.getCell(1, 1).font = { bold: true, size: 15, color: { argb: colors.white } };
  ws.getCell(1, 1).fill = fill(colors.navy);
  const lines = [
    ["Units", "All shipments, orders and allocated volumes are in LAKH (1 lakh = 100,000). All GMV figures are in INR CRORE. ASP is INR per order (a rate, not in lakh). GMV (INR Cr) = Orders (lakh) × ASP (INR)."],
    ["Delhivery data", "Delhivery Expert client exports for every month Dec'25-Oct'26 (folder 01_Inputs/Delhivery/Raw Expert Data). Observed Delhivery shipments = Delivered + DTO + RTO, all client categories. Totals tie to the Expert files exactly — see Source Reconciliation and the first rows of Final Summary."],
    ["XpressBees data", "XpressBees client-level daily data exists only for Jul'26-Oct'26, so XpressBees columns are blank (0) for Dec'25-Jun'26."],
    ["ASP — actual", "Clients that are players in our data (Flipkart, Amazon, Meesho, Myntra, Nykaa, Ajio, FirstCry, Shopsy, Snapdeal, Mamaearth etc.) use that player's ACTUAL ASP for each month: Logistics Demand_FY26 (Demand_Data) for Dec'25-Sep'26 and the Elogistics data format Oct'26 input for Oct'26. Nykaa's carrier account = GMV-weighted blend of Nykaa BPC and Nykaa fashion."],
    ["ASP — assumed", "All other clients (unbranded / random seller accounts) never borrow another client's ASP. Their ASP is an ASSUMPTION = median of the actual ASPs of the category peer players for that same month, so it moves month by month. Peer lists are shown in Monthly ASP."],
    ["Carried forward", "If a player has no ASP in a month the latest earlier value is carried forward; these months are listed in the Source / Notes column of Monthly ASP."],
    ["Orders & shares", "Delhivery and XpressBees shares now come from the Supply x Demand 2x2 (v2), month by month (sheet '2x2 Shares'). Platforms in the 2x2 (Meesho, Ajio, Nykaa, Flipkart, Myntra, Amazon) use their own row. Every other client (other e-com / D2C, B2B and Others) uses the 'Others - ecom, D2C' row: Delhivery + XpressBees together = that row's total, split by the client's own Jul-Oct'26 Delhivery vs XpressBees mix. Estimated orders: Jul-Oct'26 = (Delhivery + XpressBees observed) ÷ (Delhivery % + XpressBees %); Dec'25-Jun'26 (no XpressBees client data) = Delhivery observed ÷ Delhivery %. Never below the observed shipments."],
    ["GMV", "Client GMV (INR Cr) = Estimated orders (lakh) × that month's ASP. Carrier GMV = carrier allocated shipments (lakh) × that month's ASP."],
    ["GMV hypothesis", "Benchmark Shipped GMV = shipped ITEMS × ASP per item. Our GMV = PARCELS × ASP, and one parcel can hold several items (Myntra ~1.6, Ajio ~1.7, Nykaa ~2.9 items per parcel), so our GMV is understated for multi-item platforms. Monthly Client Analysis columns AE-AP test the fix: Hypothesis GMV = parcels × items per parcel × ASP per item, and compare it with the benchmark (Delta % hypothesis vs current). Existing GMV columns are unchanged."],
    ["Business model", "Every client is tagged Marketplace (multi-brand platforms: Meesho, Flipkart, Amazon, Nykaa, Ajio, Myntra, FirstCry, e-pharmacies, etc.), B2C (brands and online sellers shipping to consumers - D2C is included here), B2B (supply to businesses, e.g. Superstore by Nykaa, Udaan, Moglix) or Others (logistics aggregators / 3PLs, BFSI card & document dispatch, courier franchises / C2C, unidentified). 'Business Model - Detail' gives the sub-type. Small sellers without a verified identity default to B2C."],
    ["Sheet guide", "Final Summary → month totals. Monthly / Cumulative Category Analysis → category roll-ups. Monthly Client Analysis → one row per client per month. Cumulative Client Analysis → Dec'25-Oct'26 per client. Monthly ASP → every ASP used, by month. Client Mapping → category, client type, Oct'26 shares and own carrier mix. 2x2 Shares → month-wise Delhivery / XpressBees % by platform. Raw Client Inputs → source rows (lakh plus original count)."],
  ];
  lines.forEach(([a, b], i) => {
    const r = 3 + i;
    putRow(ws, r, [{ v: a, bold: true, wrap: true }, { v: b, wrap: true }]);
    ws.getRow(r).height = 48;
  });
  await ws.commit();
}

// ---- Raw Client Inputs
{
  const headers = ["Month", "Logistics Player", "Source Client Name", "Client Key", "Source Account Category", "Shipments (Lakh)", "Source File", "Source Sheet", "Source Rows / Entries", "Input Notes", "Source Client Group", "Shipments (Count, as in source)"];
  const ws = newSheet("Raw Client Inputs", { xSplit: 2, widths: [12, 18, 38, 28, 22, 18, 40, 24, 22, 20, 26, 22] , num: [6, 12] });
  title(ws, "Raw Client Inputs — Dec'25-Oct'26", "One row per source client account per month. Delhivery = Expert exports Dec'25-Oct'26; XpressBees = daily FW + RVP Jul-Oct'26. Shipments shown in LAKH; the original count is kept in the last column for audit.", headers.length);
  headerRow(ws, headers);
  filterTo(ws, rawLast, headers.length);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  rawRecords.forEach((rec, i) => {
    putRow(ws, rawDataStart + i, [
      rec.month, rec.carrier, rec.name, rec.key, rec.sourceCategory,
      { v: rec.shipments / LAKH, fmt: FMT.lakh4 }, rec.sourceFile, rec.sourceSheet,
      rec.sourceLocation || rec.sourceCount, rec.note, rec.sourceGroup, { v: rec.shipments, fmt: FMT.int },
    ]).commit();
  });
  await ws.commit();
}
console.log("raw done", rawRecords.length);

// ---- Client Mapping
{
  const headers = ["Client Key", "Mapped Client Name", "Delhivery Source Names", "XpressBees Source Names", "Category", "Subcategory", "Mapping Confidence", "Category Method", "XpressBees Source Category", "Research Source IDs", "Research / Mapping Notes", "Months Present", "ASP Type & Source (month-wise values in Monthly ASP)", "ASP Oct'26 (INR/order)", "Observed Delhivery Shipments Jul-Oct'26 (Lakh)", "Observed XpressBees Shipments Jul-Oct'26 (Lakh)", "Delhivery Share Oct'26 (month-wise in Monthly Client Analysis)", "XpressBees Share Oct'26", "Other Logistics Share Oct'26", "Share Basis / Rationale", "Company Name", "Founded Year", "Company Size / Market Cap", "Parent Company / Acquired By", "Total Funding Raised to Date", "Funding Rounds", "Company Research Status", "Company Research Notes", "Company Source IDs", "Client Type", "Client Type Basis", "Source Client Groups", "Observed Delhivery Shipments Dec'25-Jun'26 (Lakh)", "Observed Delhivery Shipments Dec'25-Oct'26 (Lakh)", "ASP Type", "Business Model (B2C / B2B / Marketplace / Others)", "Business Model - Detail", "2x2 Row Used for Shares", "Client's Own Delhivery Mix (Delhivery ÷ (Delhivery + XpressBees))"];
  const ws = newSheet("Client Mapping", { xSplit: 2, widths: [28, 32, 50, 40, 18, 28, 18, 28, 20, 18, 60, 40, 70, 16, 20, 20, 16, 16, 16, 70, 40, 12, 40, 40, 40, 24, 36, 60, 24, 16, 60, 24, 22, 22, 12, 20, 42, 26, 22] , num: [...span(14, 19), 33, 34, 39] });
  title(ws, "Client Mapping, Categorisation, ASP Basis & Share Assumptions", "Volumes in LAKH. Delhivery / XpressBees shares come from the Supply x Demand 2x2 (sheet '2x2 Shares'); columns Q-S show Oct'26, monthly rows use their own month. Other clients split the 'Others - ecom, D2C' row total by their own Jul-Oct'26 mix (column AM). ASP Type = Actual (player in our data) or Assumed (category peer median, month-wise).", headers.length);
  headerRow(ws, headers);
  filterTo(ws, mapLast, headers.length);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  const octIdx = monthOrder.get("Oct'26");
  const octCol = shareCol(octIdx);
  clients.forEach((c, i) => {
    const r = 5 + i;
    const O = c.dObsOverlap / LAKH, P = c.xObsOverlap / LAKH, AG = c.dObsPre / LAKH;
    putRow(ws, r, [
      c.key, c.name, c.dNames.join("; "), c.xNames.join("; "), c.category, c.subcategory,
      { v: c.confidence, fill: String(c.confidence).toLowerCase().startsWith("low") ? colors.lightCopper : undefined },
      c.method, c.sourceCategories.join("; "), (c.sourceIds ?? []).join("; "), c.note ?? "",
      [...c.monthKeys].sort((a, b) => monthOrder.get(a) - monthOrder.get(b)).join(", "),
      c.aspSource, { v: c.aspSeries[octIdx].asp, fmt: FMT.inr },
      { v: O, fmt: FMT.obs }, { v: P, fmt: FMT.lakh4 },
      { f: shareF("d", c, octCol, `$AM${r}`), v: c.delhiveryShare, fmt: FMT.pct },
      { f: shareF("x", c, octCol, `$AM${r}`), v: c.xpressShare, fmt: FMT.pct },
      { f: `1-Q${r}-R${r}`, v: c.otherShare, fmt: FMT.pct },
      c.shareBasis,
      c.companyProfile.companyName, c.companyProfile.foundedYear, c.companyProfile.companySize, c.companyProfile.parentCompany,
      c.companyProfile.fundingRaised, c.companyProfile.fundingRounds, c.companyProfile.researchStatus, c.companyProfile.researchNotes,
      c.companyProfile.sourceIds.join("; "), c.clientType, c.clientTypeBasis, [...c.sourceGroups].sort().join("; "),
      { v: AG, fmt: FMT.lakh4 }, { v: c.dObsAll / LAKH, fmt: FMT.lakh4 },
      { v: c.aspType, fill: c.aspType === "Actual" ? colors.lightGreen : colors.lightYellow },
      c.businessModel, c.businessModelDetail,
      SEGMENTS[c.segment],
      c.ownMix == null ? { v: "-", align: "center" } : { f: `IF(O${r}+P${r}>0,O${r}/(O${r}+P${r}),IF(AG${r}>0,1,""))`, v: c.ownMix, fmt: FMT.pct },
    ]).commit();
  });
  await ws.commit();
}
console.log("mapping done", clients.length);

// ---- Monthly ASP
{
  const headers = ["ASP Type", "Lookup Key", "Player / Category", "Subcategory", "Applied To / Peer Players", "Basis", ...months.map((m) => m.label), "Source / Notes", "Carrier clients using this ASP"];
  const ws = newSheet("Monthly ASP", { xSplit: 3, widths: [12, 30, 32, 28, 60, 44, ...months.map(() => 12), 80, 18] , num: span(7, 17) });
  title(ws, "Monthly ASP (INR per order) — Dec'25-Oct'26", "ACTUAL rows = the player's own ASP each month from Logistics Demand_FY26 (Dec'25-Sep'26) and the E-log Oct'26 input. ASSUMED rows = month-wise median of the listed category peers; used for every client that is not one of these players. Carried-forward months are listed in Source / Notes.", headers.length);
  headerRow(ws, headers);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  const usage = new Map();
  for (const c of clients) {
    const k = c.playerRow ? c.playerRow.key : c.catRow.key;
    usage.set(k, (usage.get(k) ?? 0) + 1);
  }
  aspSheetRows.forEach((row, i) => {
    const r = aspFirst + i;
    const actual = row.type === "Actual";
    const tint = actual ? colors.lightGreen : colors.lightYellow;
    const carried = row.series.map((x, j) => x.carried ? months[j].label : null).filter(Boolean);
    const matchedClients = actual ? clients.filter((c) => c.playerRow?.key === row.key).map((c) => c.name) : [];
    putRow(ws, r, [
      { v: row.type, fill: tint }, row.key, actual ? row.player : row.category, actual ? "" : row.subcategory,
      actual ? (matchedClients.join("; ") || "No matching carrier client") : row.peers.join(", "),
      row.basis,
      ...row.series.map((x) => ({ v: x.asp, fmt: FMT.inr, fill: x.carried ? colors.lightCopper : undefined })),
      actual
        ? `Dec'25-Sep'26: Logistics Demand_FY26 / Demand_Data ASP (INR '000 × 1,000). Oct'26: ${row.series[months.length - 1].src}.${carried.length ? ` Carried forward: ${carried.join(", ")}.` : ""}`
        : `Median of positive peer ASPs for the month; peers with a value per month: ${row.series.map((x, j) => `${months[j].label} ${x.n}`).join(", ")}.`,
      { v: usage.get(row.key) ?? 0, fmt: FMT.int },
    ]).commit();
  });
  await ws.commit();
}
console.log("asp done", aspSheetRows.length);

// ---- Share Assumptions
{
  const ws = newSheet("Share Assumptions", { widths: [34, 22, 22, 22, 90, 70] , num: [2, 3, 4] });
  title(ws, "Logistics Share Assumptions", "Delhivery and XpressBees shares come from the Supply x Demand 2x2 (v2), month by month. The old flat 40% / 10% / 50% split is no longer used.", 6);
  headerRow(ws, ["Client group", "Delhivery Share", "XpressBees Share", "Other Logistics Share", "Rule", "Notes"]);
  const oc = shareCol(months.length - 1);
  const rowsDef = [
    ["Platforms in the 2x2 (Meesho, Ajio, Nykaa + Nykaa Fashion, Flipkart, Myntra, Amazon)", "Month-wise 2x2", "Month-wise 2x2", "1 − Delhivery − XpressBees", "Each month uses that platform's Delhivery % and XpressBees % of its total shipments from the 2x2 (sheet '2x2 Shares').", "Estimated orders therefore tie to the platform's demand in the data model."],
    ["Other e-com / D2C, B2B and Others clients", "Row total × own mix", "Row total × (1 − own mix)", "1 − Delhivery − XpressBees", "Delhivery + XpressBees together = that month's 'Others - ecom, D2C' row total; split by the client's own Jul-Oct'26 Delhivery vs XpressBees mix (Client Mapping column AM).", "B2B / Others clients are not in the 2x2; they use the same row (user decision 2026-12-01)."],
    ["…seen only in Delhivery Dec'25-Jun'26", "Row total", { v: 0, fmt: FMT.pct }, "1 − Delhivery", "No XpressBees client data exists before Jul'26, so own mix = 100% Delhivery.", ""],
    ["…no observed shipments", { f: `${SH}!${oc}${delRow(OTHERS_SEG)}`, v: sxdShare(months[months.length - 1].key, OTHERS_SEG).d, fmt: FMT.pct }, { f: `${SH}!${oc}${xbRow(OTHERS_SEG)}`, v: sxdShare(months[months.length - 1].key, OTHERS_SEG).x, fmt: FMT.pct }, "1 − Delhivery − XpressBees", "Row Delhivery % and XpressBees % used as is (Oct'26 values shown).", ""],
    ["Estimated orders", "", "", "", "Jul-Oct'26: (Delhivery + XpressBees observed) ÷ (Delhivery % + XpressBees %). Dec'25-Jun'26: Delhivery observed ÷ Delhivery %. Never below observed shipments.", "Shopsy has 0% Delhivery in the 2x2, so the tiny ShopsyWorld account uses the Others row."],
  ];
  rowsDef.forEach((row, k) => {
    putRow(ws, 5 + k, row.map((v, n) => (n >= 4 && typeof v === "string") ? { v, wrap: true } : v));
    ws.getRow(5 + k).height = 48;
    ws.getRow(5 + k).commit();
  });
  await ws.commit();
}

// ---- 2x2 Shares (month-wise Delhivery % / XpressBees % by platform, from the v2 matrix)
{
  const headers = ["Platform (2x2 row)", ...months.map((m) => m.label), "Source"];
  const ws = newSheet("2x2 Shares", { xSplit: 1, widths: [30, ...months.map(() => 11), 70] , num: span(2, 12) });
  title(ws, "Delhivery and XpressBees Share of Each Platform — from the Supply x Demand 2x2 (v2)", "Share = carrier's shipments for the platform ÷ the platform's total shipments, per month. Values from eLogistics Datamodel_Final_SxD_v2.xlsx tab SupplyXDemand_v2 (portal file src/data/sxd_v2.json).", headers.length);
  headerRow(ws, headers);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  SEGMENTS.forEach((name, seg) => {
    putRow(ws, delRow(seg), [{ v: `${name} — Delhivery %`, bold: seg === OTHERS_SEG }, ...months.map((m) => ({ v: sxdShare(m.key, seg).d, fmt: FMT.pct, fill: colors.lightBlue })), "2x2 v2: Delhivery ÷ platform demand"]).commit();
  });
  putRow(ws, 14, [{ v: "XpressBees", bold: true }]).commit();
  putRow(ws, 15, [{ v: "Platform (2x2 row)", bold: true }, ...months.map((m) => ({ v: m.label, bold: true })), ""]).commit();
  SEGMENTS.forEach((name, seg) => {
    putRow(ws, xbRow(seg), [{ v: `${name} — XpressBees %`, bold: seg === OTHERS_SEG }, ...months.map((m) => ({ v: sxdShare(m.key, seg).x, fmt: FMT.pct, fill: colors.lightBlue })), "2x2 v2: XpressBees ÷ platform demand"]).commit();
  });
  putRow(ws, 25, [{ v: "Platform demand (Mn shipments)", bold: true }]).commit();
  SEGMENTS.forEach((name, seg) => {
    putRow(ws, 26 + seg, [name, ...months.map((m) => ({ v: sxd.months[m.key].demand[seg], fmt: "#,##0.0" })), "2x2 v2 demand row"]).commit();
  });
  await ws.commit();
}

// ---- GMV hypothesis (count items, not parcels): cells AE..AP of Monthly Client Analysis
function hypothesisCells(d, r) {
  const bm = d.bm;
  if (!bm || d.bench == null || !(d.estimated > 0)) return Array(13).fill({ v: "NA", center: true });
  // Flipkart / Amazon ASP in our data comes from their own tabs (value per order); every other player's ASP is per item
  const perOrder = d.key === "flipkart" || d.key === "amazon";
  const aspItem = perOrder ? d.asp / bm.basket : d.asp;
  const rawIpp = bm.items / d.estimated;
  const capped = rawIpp > bm.basket; // a parcel cannot hold more items than an order
  const ipp = capped ? bm.basket : rawIpp;
  const hyp = d.estimated * ipp * aspItem / CR;
  const gap = (hyp - d.bench) / d.bench;
  const result = capped && gap < -0.1 && d.client.segment === OTHERS_SEG // 2x2 platforms carry their full parcel volume
    ? "Not matched: we see only part of this client's parcels (Delhivery + XpressBees capture is incomplete)"
    : Math.abs(gap) <= 0.1 ? "Matched (within ±10%): gap was the parcel vs item count"
    : gap > 0 ? "Hypothesis above benchmark: our ASP per item is higher than the benchmark's"
    : "Hypothesis below benchmark: our ASP per item is lower than the benchmark's";
  return [
    { v: bm.orders, fmt: FMT.lakh2 },
    { v: bm.items, fmt: FMT.lakh2 },
    { v: bm.basket, fmt: "0.00" },
    { v: bm.asp, fmt: FMT.inr },
    { f: `IFERROR(I${r}/AE${r},"NA")`, v: d.estimated / bm.orders, fmt: "0.00" },
    { f: `IFERROR(MIN(AF${r}/I${r},AG${r}),"NA")`, v: ipp, fmt: "0.00" },
    { v: perOrder ? "Per order" : "Per item", center: true },
    { f: `IF(AK${r}="Per order",J${r}/AG${r},J${r})`, v: aspItem, fmt: FMT.inr },
    { f: `I${r}*AJ${r}*AL${r}/100`, v: hyp, fmt: FMT.gmv },
    { f: `AM${r}-AC${r}`, v: hyp - d.bench, fmt: FMT.gmv },
    { f: `IFERROR(AN${r}/AC${r},"NA")`, v: (hyp - d.bench) / d.bench, fmt: FMT.pct },
    { f: `IFERROR(AD${r}/AC${r},"NA")`, v: (d.gmv - d.bench) / d.bench, fmt: FMT.pct },
    result,
  ];
}

// ---- Monthly Client Analysis
const monthlyHeaders = [
  "Month", "Client Name", "Category", "Subcategory", "Client Type",
  "Observed Delhivery Shipments (Lakh)", "Observed XpressBees Shipments (Lakh)", "Observed Combined Shipments (Lakh)",
  "Estimated Total Orders (Lakh)", "ASP for the Month (INR/order)", "Estimated Total GMV (INR Cr)",
  "Delhivery Share", "Delhivery Allocated Shipments (Lakh)", "Delhivery GMV (INR Cr)",
  "XpressBees Share", "XpressBees Allocated Shipments (Lakh)", "XpressBees GMV (INR Cr)",
  "Other Logistics Share", "Other Logistics Allocated Shipments (Lakh)", "Other Logistics GMV (INR Cr)",
  "Client Key", "ASP Type (Actual / Assumed)", "ASP Source / Assumption", "Logistics Share Source / Assumption",
  "Mapping Confidence", "Research Notes / Rationale",
  "Business Model", "Business Model - Detail", "GMV by Benchmarks (INR Cr)", "Delta: Our GMV − Benchmark GMV (INR Cr)",
  "Hypothesis: Benchmark Orders (Lakh)", "Hypothesis: Benchmark Shipped Items (Lakh)", "Hypothesis: Benchmark Items per Order", "Hypothesis: Benchmark ASP per Item (INR)",
  "Hypothesis: Our Parcels ÷ Benchmark Orders", "Hypothesis: Items per Parcel (Benchmark Items ÷ Our Parcels, max = Items per Order)", "Hypothesis: Our ASP Basis (Per item / Per order)", "Hypothesis: Our ASP per Item (INR)",
  "Hypothesis GMV (INR Cr) = Parcels × Items per Parcel × ASP per Item", "Delta: Hypothesis GMV − Benchmark GMV (INR Cr)", "Delta %: Hypothesis vs Benchmark", "Delta %: Current GMV vs Benchmark", "Hypothesis Result",
];
{
  const ws = newSheet("Monthly Client Analysis", { xSplit: 2, zoom: 86, widths: [11, 36, 18, 26, 16], num: [...span(6, 20), 22, 25, 27, ...span(29, 42)], widthsAfter: { 43: 70 }, hidden: [21, 23, 24, 26, 28] });
  ws.getColumn(21).hidden = true;
  title(ws, "Monthly Client-Level Shipments & GMV — Dec'25-Oct'26 (Lakh)", "One row per client per month. GMV by Benchmarks = Redseer Benchmarks 'Shipped GMV' (INR Cr) for clients that are benchmarked players (Flipkart and Amazon ex grocery); NA = not in benchmarks. HYPOTHESIS columns (AE-AP): benchmarks value GMV as ITEMS × price per item, but a parcel often carries several items, so Hypothesis GMV = our parcels × items per parcel × our ASP per item (Flipkart and Amazon ASP is per order, so it is first divided by items per order; items per parcel is capped at items per order). Hypothesis Result explains each row. Volumes in LAKH, GMV in INR CRORE, ASP in INR/order and changes month by month (Monthly ASP). GMV = Orders × ASP for that month. XpressBees has client data only from Jul'26.", monthlyHeaders.length);
  headerRow(ws, monthlyHeaders);
  filterTo(ws, monthlyLast, monthlyHeaders.length);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  monthlyMeta.forEach((d, i) => {
    const r = monthlyStart + i;
    const mr = mapRowByKey.get(d.key);
    const c = d.client;
    const dA = d.estimated * d.dS, xA = d.estimated * d.xS, oA = d.estimated * d.oS;
    const mcol = shareCol(monthOrder.get(d.month));
    const mix = `'Client Mapping'!$AM$${mr}`;
    putRow(ws, r, [
      d.month, c.name, c.category, c.subcategory,
      { f: `'Client Mapping'!AD${mr}`, v: c.clientType },
      { f: d.refsD.length ? `${sumRefs(d.refsD.map((x) => `'Raw Client Inputs'!F${x}`))}` : "0", v: d.dObs, fmt: FMT.obs },
      { f: d.refsX.length ? `${sumRefs(d.refsX.map((x) => `'Raw Client Inputs'!F${x}`))}` : "0", v: d.xObs, fmt: FMT.lakh4 },
      { f: `F${r}+G${r}`, v: d.combined, fmt: FMT.lakh4 },
      { f: d.hasX ? `IF(L${r}+O${r}>0,MAX(H${r}/(L${r}+O${r}),H${r}),H${r})` : `IF(L${r}>0,MAX(F${r}/L${r},H${r}),H${r})`, v: d.estimated, fmt: FMT.lakh4 },
      { f: monthAspFormula(r), v: d.asp, fmt: FMT.inr },
      { f: `I${r}*J${r}/100`, v: d.gmv, fmt: FMT.gmv },
      { f: shareF("d", c, mcol, mix), v: d.dS, fmt: FMT.pct },
      { f: `I${r}*L${r}`, v: dA, fmt: FMT.lakh4 },
      { f: `M${r}*J${r}/100`, v: dA * d.asp / CR, fmt: FMT.gmv },
      { f: shareF("x", c, mcol, mix), v: d.xS, fmt: FMT.pct },
      { f: `I${r}*O${r}`, v: xA, fmt: FMT.lakh4 },
      { f: `P${r}*J${r}/100`, v: xA * d.asp / CR, fmt: FMT.gmv },
      { f: `1-L${r}-O${r}`, v: d.oS, fmt: FMT.pct },
      { f: `I${r}*R${r}`, v: oA, fmt: FMT.lakh4 },
      { f: `S${r}*J${r}/100`, v: oA * d.asp / CR, fmt: FMT.gmv },
      d.key, c.aspType, c.aspSource, c.shareBasis, c.confidence, c.note ?? "",
      { f: `'Client Mapping'!AJ${mr}`, v: c.businessModel }, { f: `'Client Mapping'!AK${mr}`, v: c.businessModelDetail },
      d.bench == null ? { v: "NA", center: true } : { v: d.bench, fmt: FMT.gmv },
      d.bench == null ? { v: "NA", center: true } : { f: `K${r}-AC${r}`, v: d.gmv - d.bench, fmt: FMT.gmv },
      ...hypothesisCells(d, r),
    ]).commit();
  });
  await ws.commit();
}
console.log("monthly done", monthlyMeta.length);

// ---- Cumulative Client Analysis
const cumulativeHeaders = [
  "Period", "Client Name", "Category", "Subcategory",
  "Observed Delhivery Shipments (Lakh)", "Observed XpressBees Shipments (Lakh)", "Observed Combined Shipments (Lakh)",
  "Estimated Total Orders (Lakh)", "Weighted ASP (INR/order)", "Estimated Total GMV (INR Cr)",
  "Delhivery Share", "Delhivery Allocated Shipments (Lakh)", "Delhivery GMV (INR Cr)",
  "XpressBees Share", "XpressBees Allocated Shipments (Lakh)", "XpressBees GMV (INR Cr)",
  "Other Logistics Share", "Other Logistics Allocated Shipments (Lakh)", "Other Logistics GMV (INR Cr)",
  "Client Key", "ASP Type (Actual / Assumed)", "ASP Source / Assumption", "Logistics Share Source / Assumption",
  "Mapping Confidence", "Research Notes / Rationale", "Client Type",
  "Company Name", "Founded Year", "Company Size / Market Cap", "Parent Company / Acquired By",
  "Total Funding Raised to Date", "Funding Rounds", "Company Research Status", "Company Research Notes", "Company Source IDs",
  "Business Model", "Business Model - Detail",
];
{
  const ws = newSheet("Cumulative Client Analysis", { xSplit: 2, zoom: 86, widths: [16, 36, 18, 26, ...Array(15).fill(NUMW), 24, NUMW, 70, 70, NUMW, 60, 16, 40, 12, 40, 40, 40, 24, 36, 60, 24, NUMW, 42], hidden: [20, 22, 23, 25, 37] });
  title(ws, `Cumulative Client-Level Shipments & GMV — ${PERIOD_ALL} (Lakh)`, "Sum of the monthly client rows (Delhivery 11 months, XpressBees Jul-Oct'26). Weighted ASP = cumulative GMV (Cr) × 100 ÷ cumulative orders (lakh). Carrier shares = cumulative allocated ÷ cumulative orders (month-wise 2x2 shares).", cumulativeHeaders.length);
  headerRow(ws, cumulativeHeaders);
  filterTo(ws, cumulativeLast, cumulativeHeaders.length);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  const profileCols = ["U", "V", "W", "X", "Y", "Z", "AA", "AB", "AC"];
  cumulativeMeta.forEach((d, i) => {
    const r = cumulativeStart + i;
    const c = d.client;
    const mr = mapRowByKey.get(c.key);
    const refs = (col) => sumRefs(d.rows.map((x) => `'Monthly Client Analysis'!${col}${x}`));
    const p = c.companyProfile;
    const profileValues = [p.companyName, p.foundedYear, p.companySize, p.parentCompany, p.fundingRaised, p.fundingRounds, p.researchStatus, p.researchNotes, p.sourceIds.join("; ")];
    putRow(ws, r, [
      PERIOD_ALL, c.name, c.category, c.subcategory,
      { f: refs("F"), v: d.dObs, fmt: FMT.obs },
      { f: refs("G"), v: d.xObs, fmt: FMT.lakh4 },
      { f: `E${r}+F${r}`, v: d.combined, fmt: FMT.lakh4 },
      { f: refs("I"), v: d.estimated, fmt: FMT.lakh4 },
      { f: `IFERROR(J${r}*100/H${r},0)`, v: d.estimated > 0 ? d.gmv * CR / d.estimated : 0, fmt: FMT.inr },
      { f: refs("K"), v: d.gmv, fmt: FMT.gmv },
      { f: `IFERROR(L${r}/H${r},0)`, v: d.estimated ? d.dA / d.estimated : 0, fmt: FMT.pct },
      { f: refs("M"), v: d.dA, fmt: FMT.lakh4 },
      { f: refs("N"), v: d.dg, fmt: FMT.gmv },
      { f: `IFERROR(O${r}/H${r},0)`, v: d.estimated ? d.xA / d.estimated : 0, fmt: FMT.pct },
      { f: refs("P"), v: d.xA, fmt: FMT.lakh4 },
      { f: refs("Q"), v: d.xg, fmt: FMT.gmv },
      { f: `IFERROR(R${r}/H${r},0)`, v: d.estimated ? d.oA / d.estimated : 0, fmt: FMT.pct },
      { f: refs("S"), v: d.oA, fmt: FMT.lakh4 },
      { f: refs("T"), v: d.og, fmt: FMT.gmv },
      c.key, c.aspType, c.aspSource, c.shareBasis, c.confidence, c.note ?? "",
      { f: `'Client Mapping'!AD${mr}`, v: c.clientType },
      ...profileValues.map((v, j) => ({ f: `'Client Mapping'!${profileCols[j]}${mr}`, v })),
      { f: `'Client Mapping'!AJ${mr}`, v: c.businessModel }, { f: `'Client Mapping'!AK${mr}`, v: c.businessModelDetail },
    ]).commit();
  });
  await ws.commit();
}
console.log("cumulative done", cumulativeMeta.length);

// ---- Category sheets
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
{
  const fixed = new Set(categoryDefinitions.map((x) => `${x[1]}|${x[2]}`));
  for (const client of clients) {
    const k = `${client.category}|${client.subcategory}`;
    if (client.category === "Others" && !fixed.has(k)) { categoryDefinitions.push(["Subcategory", client.category, client.subcategory]); fixed.add(k); }
  }
}
const categoryHeaders = [
  "Month / Period", "Aggregation Level", "Category", "Subcategory", "Estimated Total Orders (Lakh)",
  "Weighted ASP (INR/order)", "Total GMV (INR Cr)", "Delhivery Allocated Shipments (Lakh)",
  "Delhivery GMV (INR Cr)", "Delhivery Share", "XpressBees Allocated Shipments (Lakh)",
  "XpressBees GMV (INR Cr)", "XpressBees Share", "Other Allocated Shipments (Lakh)",
  "Other GMV (INR Cr)", "Other Share", "Observed Delhivery Shipments (Lakh)", "Observed XpressBees Shipments (Lakh)",
];
async function addCategorySheet(sheetName, mode) {
  const monthly = mode === "monthly";
  const src = monthly ? "Monthly Client Analysis" : "Cumulative Client Analysis";
  const last = monthly ? monthlyLast : cumulativeLast;
  // column letters in the source sheet: orders, GMV, D alloc, D GMV, X alloc, X GMV, O alloc, O GMV, obs D, obs X
  const C = monthly
    ? { o: "I", g: "K", d: "M", dg: "N", x: "P", xg: "Q", ot: "S", og: "T", od: "F", ox: "G" }
    : { o: "H", g: "J", d: "L", dg: "M", x: "O", xg: "P", ot: "R", og: "S", od: "E", ox: "F" };
  const rows = monthly ? monthlyMeta : cumulativeMeta;
  const ws = newSheet(sheetName, { xSplit: 4, widths: [16, 16, 18, 30], num: span(5, 18) });
  title(ws, monthly ? "Monthly Category & Subcategory Analysis — Dec'25-Oct'26 (Lakh)" : `Cumulative Category & Subcategory Analysis — ${PERIOD_ALL} (Lakh)`, "Formula-driven from the client analysis. Volumes in LAKH, GMV in INR CRORE. Weighted ASP = GMV (Cr) × 100 ÷ orders (lakh), so it moves with the month-wise client ASPs.", categoryHeaders.length);
  headerRow(ws, categoryHeaders);
  const periods = monthly ? months.map((m) => m.label) : [PERIOD_ALL];
  const total = periods.length * categoryDefinitions.length;
  filterTo(ws, 4 + total, categoryHeaders.length);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  let r = 5;
  for (const period of periods) {
    const inPeriod = monthly ? rows.filter((x) => x.month === period) : rows;
    for (const [level, cat, sub] of categoryDefinitions) {
      const isTotal = level === "Category total";
      const sel = inPeriod.filter((x) => x.client.category === cat && (isTotal || x.client.subcategory === sub));
      const acc = sel.reduce((a, x) => {
        const asp = monthly ? x.asp : (x.estimated > 0 ? x.gmv * CR / x.estimated : 0);
        a.o += x.estimated; a.g += x.estimated * asp / CR;
        if (monthly) {
          a.d += x.estimated * x.dS; a.dg += x.estimated * x.dS * asp / CR;
          a.x += x.estimated * x.xS; a.xg += x.estimated * x.xS * asp / CR;
          a.ot += x.estimated * x.oS; a.og += x.estimated * x.oS * asp / CR;
        } else {
          a.d += x.dA; a.dg += x.dg; a.x += x.xA; a.xg += x.xg; a.ot += x.oA; a.og += x.og;
        }
        a.od += x.dObs; a.ox += x.xObs;
        return a;
      }, { o: 0, g: 0, d: 0, dg: 0, x: 0, xg: 0, ot: 0, og: 0, od: 0, ox: 0 });
      const crit = (monthly ? `,'${src}'!$A$5:$A$${last},$A${r}` : "") + `,'${src}'!$C$5:$C$${last},$C${r}` + (isTotal ? "" : `,'${src}'!$D$5:$D$${last},$D${r}`);
      const S = (col) => `SUMIFS('${src}'!$${col}$5:$${col}$${last}${crit})`;
      const tint = undefined; // no fills (house format)
      const cell = (f, v, fmt) => ({ f, v, fmt, fill: tint });
      putRow(ws, r, [
        { v: period, fill: tint }, { v: level, fill: tint }, { v: cat, fill: tint }, { v: sub, fill: tint },
        cell(S(C.o), acc.o, FMT.lakh2), cell(`IFERROR(G${r}*100/E${r},0)`, acc.o ? acc.g * CR / acc.o : 0, FMT.inr), cell(S(C.g), acc.g, FMT.lakh2),
        cell(S(C.d), acc.d, FMT.lakh2), cell(S(C.dg), acc.dg, FMT.lakh2), cell(`IFERROR(H${r}/E${r},0)`, acc.o ? acc.d / acc.o : 0, FMT.pct),
        cell(S(C.x), acc.x, FMT.lakh2), cell(S(C.xg), acc.xg, FMT.lakh2), cell(`IFERROR(K${r}/E${r},0)`, acc.o ? acc.x / acc.o : 0, FMT.pct),
        cell(S(C.ot), acc.ot, FMT.lakh2), cell(S(C.og), acc.og, FMT.lakh2), cell(`IFERROR(N${r}/E${r},0)`, acc.o ? acc.ot / acc.o : 0, FMT.pct),
        cell(S(C.od), acc.od, FMT.lakh2), cell(S(C.ox), acc.ox, FMT.lakh2),
      ]).commit();
      r++;
    }
  }
  await ws.commit();
}
await addCategorySheet("Monthly Category Analysis", "monthly");
await addCategorySheet("Cumulative Category Analysis", "cumulative");
console.log("category done");

// ---- Source Reconciliation
const reconItems = [];
for (const month of months) {
  for (const carrier of ["Delhivery", "XpressBees"]) {
    const src = sourceTotals.get(`${carrier}|${month.label}`);
    if (!src) continue;
    const items = rawRecords.filter((x) => x.month === month.label && x.carrier === carrier);
    reconItems.push({ month: month.label, carrier, src, count: items.reduce((s, x) => s + x.sourceCount, 0), accounts: items.length, input: items.reduce((s, x) => s + x.shipments, 0) });
  }
}
const reconRowOf = new Map(reconItems.map((x, i) => [`${x.carrier}|${x.month}`, 5 + i]));
{
  const headers = ["Month", "Carrier", "Source Client Rows / Entries", "Normalized Input Accounts", "Source Reference Total (Lakh)", "Normalized Input Total (Lakh)", "Variance (Lakh)", "Status", "Data Analysis Total (Lakh)", "Source Basis", "Data Notes"];
  const ws = newSheet("Source Reconciliation", { widths: [12, 14, 18, 18, 20, 20, 14, 12, 20, 44, 90] , num: span(3, 9) });
  title(ws, "Source Completeness & Reconciliation (Lakh)", "Every month's carrier input ties to its source total. Delhivery reference = Expert export (Delivered + DTO + RTO); it is also compared with the Delhivery-Shipment Share Data Analysis total where available.", headers.length);
  headerRow(ws, headers);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  reconItems.forEach((it, i) => {
    const r = 5 + i;
    const f = `SUMIFS('Raw Client Inputs'!$F$${rawDataStart}:$F$${rawLast},'Raw Client Inputs'!$A$${rawDataStart}:$A$${rawLast},A${r},'Raw Client Inputs'!$B$${rawDataStart}:$B$${rawLast},B${r})`;
    putRow(ws, r, [
      it.month, it.carrier, { v: it.count, fmt: FMT.int }, { v: it.accounts, fmt: FMT.int },
      { v: it.src.reference / LAKH, fmt: FMT.lakh2 }, { f, v: it.input / LAKH, fmt: FMT.lakh2 },
      { f: `F${r}-E${r}`, v: (it.input - it.src.reference) / LAKH, fmt: FMT.lakh4 },
      { f: `IF(ABS(G${r})<0.000001,"MATCH","CHECK")`, v: it.input === it.src.reference ? "MATCH" : "CHECK" },
      it.src.legacy == null ? "-" : { v: it.src.legacy / LAKH, fmt: FMT.lakh2 },
      it.src.basis, it.src.note,
    ]).commit();
  });
  await ws.commit();
}

// ---- Final Summary
{
  const ncol = months.length;
  const headers = ["Metric (Lakh unless stated)", ...months.map((m) => m.label), PERIOD_ALL, "Notes"];
  const ws = newSheet("Final Summary", { xSplit: 1, widths: [46, ...months.map(() => NUMW), NUMW, 90] });
  title(ws, "Delhivery + XpressBees Client Analysis — Dec'25-Oct'26", "All volumes in LAKH, GMV in INR CRORE, ASP in INR/order. Delhivery = Expert data for every month; XpressBees client data starts Jul'26.", headers.length);
  headerRow(ws, headers);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  const cumCol = colLetter(2 + ncol);
  const agg = (label, fn) => fn(monthlyMeta.filter((x) => x.month === label));
  const sumBy = (rows, f) => rows.reduce((s, x) => s + f(x), 0);
  const metricDefs = [
    ["Observed Delhivery shipments", "F", (rs) => sumBy(rs, (x) => x.dObs), "Delhivery Expert client data (Delivered + DTO + RTO)."],
    ["Observed XpressBees shipments", "G", (rs) => sumBy(rs, (x) => x.xObs), "XpressBees daily FW + RVP; available Jul-Oct'26 only."],
    ["Observed combined shipments", "H", (rs) => sumBy(rs, (x) => x.combined), "Delhivery + XpressBees observed."],
    ["Estimated total orders", "I", (rs) => sumBy(rs, (x) => x.estimated), "Observed shipments grossed up by the month-wise 2x2 Delhivery + XpressBees share."],
    ["Estimated total GMV (INR Cr)", "K", (rs) => sumBy(rs, (x) => x.gmv), "Orders × month-wise ASP ÷ 100 (INR Cr)."],
    ["Delhivery allocated shipments", "M", (rs) => sumBy(rs, (x) => x.estimated * x.dS), "Orders × month-wise Delhivery share (2x2)."],
    ["Delhivery allocated GMV (INR Cr)", "N", (rs) => sumBy(rs, (x) => x.gmv * x.dS), "Delhivery allocated shipments × month-wise ASP."],
    ["XpressBees allocated shipments", "P", (rs) => sumBy(rs, (x) => x.estimated * x.xS), "Orders × month-wise XpressBees share (2x2)."],
    ["XpressBees allocated GMV (INR Cr)", "Q", (rs) => sumBy(rs, (x) => x.gmv * x.xS), "XpressBees allocated shipments × month-wise ASP."],
    ["Other logistics allocated shipments", "S", (rs) => sumBy(rs, (x) => x.estimated * x.oS), "Orders × (1 − Delhivery − XpressBees share)."],
    ["Other logistics allocated GMV (INR Cr)", "T", (rs) => sumBy(rs, (x) => x.gmv * x.oS), "Other allocated shipments × month-wise ASP."],
  ];
  // Row 5: Expert total; row 6: variance check
  let r = 5;
  const expertRow = r;
  putRow(ws, r, [{ v: "Delhivery Expert total (source file)", bold: true },
    ...months.map((m) => { const rr = reconRowOf.get(`Delhivery|${m.label}`); return { f: `'Source Reconciliation'!E${rr}`, v: delhiveryStats.get(m.label).total / LAKH, fmt: FMT.lakh2, fill: colors.lightBlue }; }),
    { f: `SUM(B${r}:${colLetter(1 + ncol)}${r})`, v: [...delhiveryStats.values()].reduce((s, x) => s + x.total, 0) / LAKH, fmt: FMT.lakh2, fill: colors.lightBlue },
    "Delivered + DTO + RTO from the Expert export for the month."]).commit();
  r++;
  const metricRow = new Map();
  for (const [label, col, fn, note] of metricDefs) {
    metricRow.set(col, r);
    const monthVals = months.map((m) => agg(m.label, fn));
    putRow(ws, r, [label,
      ...months.map((m, j) => ({ f: `SUMIFS('Monthly Client Analysis'!$${col}$${monthlyStart}:$${col}$${monthlyLast},'Monthly Client Analysis'!$A$${monthlyStart}:$A$${monthlyLast},${colLetter(2 + j)}$4)`, v: monthVals[j], fmt: FMT.lakh2 })),
      { f: `SUM(B${r}:${colLetter(1 + ncol)}${r})`, v: monthVals.reduce((a, b) => a + b, 0), fmt: FMT.lakh2 },
      note]).commit();
    r++;
    if (col === "F") { // variance vs Expert right below observed Delhivery
      const fr = r - 1;
      putRow(ws, r, [{ v: "Check: observed Delhivery − Expert total (should be 0)", bold: true },
        ...months.map((m, j) => ({ f: `ROUND(${colLetter(2 + j)}${fr}-${colLetter(2 + j)}${expertRow},6)`, v: 0, fmt: FMT.lakh4, fill: colors.lightGreen })),
        { f: `ROUND(${cumCol}${fr}-${cumCol}${expertRow},6)`, v: 0, fmt: FMT.lakh4, fill: colors.lightGreen },
        "Zero in every month = the sheet is fully aligned with the Expert data."]).commit();
      r++;
    }
    if (col === "K") {
      const orow = metricRow.get("I"), grow = r - 1;
      const vals = months.map((m) => { const rs = monthlyMeta.filter((x) => x.month === m.label); const o = sumBy(rs, (x) => x.estimated); return o ? sumBy(rs, (x) => x.gmv) * CR / o : 0; });
      const tO = monthlyMeta.reduce((s, x) => s + x.estimated, 0), tG = monthlyMeta.reduce((s, x) => s + x.gmv, 0) * CR;
      putRow(ws, r, [{ v: "Weighted ASP (INR/order)", bold: true },
        ...months.map((m, j) => ({ f: `IFERROR(${colLetter(2 + j)}${grow}*100/${colLetter(2 + j)}${orow},0)`, v: vals[j], fmt: FMT.inr })),
        { f: `IFERROR(${cumCol}${grow}*100/${cumCol}${orow},0)`, v: tO ? tG / tO : 0, fmt: FMT.inr },
        "Total GMV (Cr) × 100 ÷ total orders (lakh); changes every month with the client ASPs."]).commit();
      r++;
    }
  }
  r++;
  ws.mergeCells(r, 1, r + 2, headers.length);
  putRow(ws, r, [{ v: `Coverage: Delhivery Expert client data for all 11 months Dec'25-Oct'26 (${[...delhiveryStats.values()].reduce((s, x) => s + x.clientRows, 0).toLocaleString("en-IN")} client rows); XpressBees daily client data Jul-Oct'26. ${clients.length.toLocaleString("en-IN")} normalized client keys. ${clients.filter((c) => c.aspType === "Actual").length} clients use a player's actual month-wise ASP; all others use the month-wise category-peer assumption (see Monthly ASP). Carrier shares are month-wise from the Supply x Demand 2x2 (v2): platform rows for Meesho / Ajio / Nykaa / Flipkart / Myntra / Amazon, the 'Others - ecom, D2C' row (split by each client's own mix) for everyone else.`, wrap: true, fill: colors.lightCopper }]);
  ws.getRow(r).height = 50;
  ws.getRow(r).commit();
  await ws.commit();
}

// ---- Research Sources
{
  const ws = newSheet("Research Sources", { widths: [22, 46, 54, 100, 38] });
  title(ws, "Research Sources & Methodology", "Client-level public identity sources are used only for category classification. ASP sources are the Logistics Demand model and the E-log monthly input.", 5);
  headerRow(ws, ["Source ID", "Name", "URL", "Evidence / Use", "Accessed"]);
  ws.getRow(1).commit(); ws.getRow(2).commit(); ws.getRow(4).commit();
  researchSources.forEach((s, i) => {
    putRow(ws, 5 + i, [s.id, s.name, s.url ? { v: { text: s.url, hyperlink: s.url } } : "Internal source workbook", s.evidence, s.accessed]).commit();
  });
  await ws.commit();
}

await wb.commit();

const monthTotals = Object.fromEntries(months.map((m) => {
  const rs = monthlyMeta.filter((x) => x.month === m.label);
  const o = rs.reduce((s, x) => s + x.estimated, 0), g = rs.reduce((s, x) => s + x.estimated * x.asp, 0);
  return [m.label, {
    expertLakh: +(delhiveryStats.get(m.label).total / LAKH).toFixed(2),
    dObsLakh: +rs.reduce((s, x) => s + x.dObs, 0).toFixed(2),
    xObsLakh: +rs.reduce((s, x) => s + x.xObs, 0).toFixed(2),
    ordersLakh: +o.toFixed(2), gmvLakh: +g.toFixed(0), wAsp: +(o ? g / o : 0).toFixed(0),
  }];
}));
{
  const vol = new Map();
  for (const d of monthlyMeta) { const k = d.client.businessModel + " | " + d.client.businessModelDetail; vol.set(k, (vol.get(k) ?? 0) + d.dObs + d.xObs); }
  console.log("BUSINESS MODEL volume (lakh, Dec-Oct, Del+XB): " + JSON.stringify([...vol].sort((a, b) => b[1] - a[1]).map(([k, v]) => [k, +v.toFixed(1)])));
  console.log("TOP CLIENTS:\n" + cumulativeMeta.slice(0, 160).map((d) => `${d.client.name} => ${d.client.businessModel} / ${d.client.businessModelDetail}`).join("\n"));
}
console.log(JSON.stringify({
  outputPath, rawInputRows: rawRecords.length, clients: clients.length,
  actualAspClients: clients.filter((c) => c.aspType === "Actual").map((c) => c.name),
  monthlyRows: monthlyMeta.length, cumulativeRows: cumulativeMeta.length,
  legacyCheck: Object.fromEntries([...delhiveryStats].map(([k, v]) => [k, v.legacy == null ? "n/a" : v.legacy === v.total ? "MATCH" : `DIFF ${v.legacy} vs ${v.total}`])),
  monthTotals,
}, null, 2));
