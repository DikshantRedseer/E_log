/**
 * Business-model filter for the Supply x Demand matrix: only Marketplace + B2C (e-commerce) volume enters it.
 * Accounts that are BFSI dispatch, logistics aggregators / 3PLs, courier franchises / C2C or B2B supply are excluded.
 * Validated against the full client-level workbook (Delhivery_XpressBees_Client_Level_Analysis_Dec25-Oct26):
 * Delhivery Marketplace + B2C reproduced within 0.2% in every month tested (Oct'26: 122.92 vs 122.94 Mn).
 */

const NON_ECOM_CL_CAT = new Set(["BFSI", "SHIPROCKET", "KARTROCKET", "NIMBUS", "FEDEX", "SHIPSTREAK"]);
const BFSI = /BANK|SBI ?CARD|\bCRED\b|PHONEPE|PAYTM(?! ?MALL)|BHARATPE|FINSERV|FINANC|INSURANCE|ONGRID|PINELABS|AUSMALL|MAILROOM|WELCOME/;
const LOGISTICS =
  /SHIPROCKET|SHIPROKET|KART ?ROCKET|NIMBUS|ITHINK|SHIPWAY|SHIPFAST|SHIPMOZO|SELLOSHIP|RAPIDSHYP|^VELOCITY|^GOEX|^TENSOR|EFLOGISTIC|^PROZO|WAREIQ|ESHOPBOX|SHIPDELIGHT|SHIPCLUES|BIGSHIP|SHIPEASO|DELHIVERY DIRECT|^FEDEX|ARAMEX|^DHL|BLUEDART|ECOM ?EXPRESS|LOGISTIC|COURIER|CARGO|SUPPLY ?CHAIN|^FYND|XPRESSBEES WALLET|BIGFOOT RETAIL/;
const FRANCHISE = /FRANCHIS|\bC2C\b|COURIER/;
const B2B = /SUPERSTORE BY NYKAA|^UDAAN|MOGLIX|INDUSTRYBUYING|JUMBOTAIL|OFBUSINESS|BIJNIS|KIRANA ?CLUB|WHOLESALE|DISTRIBUTOR/;

export type NonEcomKind = "BFSI" | "Logistics / 3PL" | "Franchise / C2C" | "B2B";

/** Returns why an account is NOT Marketplace / B2C, or null when it is e-commerce volume. */
export function nonEcomKind(accountName: unknown, clCat?: unknown): NonEcomKind | null {
  const cat = String(clCat ?? "").toUpperCase().replace(/[^A-Z]/g, "");
  const name = String(accountName ?? "").toUpperCase().trim().replace(/^[0-9A-F]{6}-/, "");
  if (cat === "BFSI" || BFSI.test(name)) return "BFSI";
  if (NON_ECOM_CL_CAT.has(cat) || LOGISTICS.test(name)) return "Logistics / 3PL";
  if (FRANCHISE.test(name)) return "Franchise / C2C";
  if (B2B.test(name)) return "B2B";
  return null;
}
