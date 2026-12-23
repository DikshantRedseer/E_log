import rawAll from "@/data/allplayers.json";
import rawTabs from "@/data/master_tabs.json";

/** Backend copies of the two internal calculation files (see scripts in the session notes). */

export type Metric = "gmv" | "aov" | "asp" | "cancel" | "rvp" | "o2s" | "total" | "fwd" | "u2r" | "rev";

export interface DemandCompany {
  row: number;
  name: string;
  sector: string | null;
  segment: string | null;
  series: Record<Metric, Record<string, number>>;
}

interface AllPlayers {
  source: { demand: string; dataModel: string; extracted: string };
  months: string[];
  companies: DemandCompany[];
  /** Logistics Demand file › Shipment Number › Actual (= Data Model demand total). */
  actual: Record<string, number>;
  dm: {
    namedDemand: Record<string, Record<string, number>>;
    demandTotal: Record<string, number>;
    supply: Record<string, Record<string, number>>;
    supplyTotal: Record<string, number>;
    captiveShare: Record<string, Record<string, number>>;
  };
}

export interface TabRow {
  row: number;
  name: string;
  unit: string | null;
  format: string;
  /** Same-sheet formula in the Sep'26 column (translated to that column). */
  formula: string | null;
  /** External link to the Data Model (the player's total) — replaced by the calculated value. */
  external: string | null;
  values: Record<string, number>;
}

export interface MasterTab {
  kind: "supply" | "demand";
  sepCol: string;
  lastRow: number;
  totalRow: number;
  rows: TabRow[];
}

export const all = rawAll as unknown as AllPlayers;
export const tabs = rawTabs as unknown as Record<string, MasterTab>;

/** Named demand players in the Data Model and the Demand-file companies behind each. */
export const NAMED_GROUPS: Record<string, string[]> = {
  Meesho: ["Meesho"],
  Flipkart: ["Flipkart ex Grocery"],
  Amazon: ["Amazon ex grocery"],
  Myntra: ["Myntra"],
  Ajio: ["Ajio"],
  "Nykaa Group": ["Nykaa BPC", "Nykaa fashion"],
  Snapdeal: ["Snapdeal"],
};

/** Master tab for each demand / supply line. */
export const DEMAND_TAB: Record<string, string> = {
  Meesho: "Meesho",
  Flipkart: "Flipkart",
  Amazon: "Amazon",
  Myntra: "Myntra",
  Ajio: "Ajio",
  "Nykaa Group": "Nykaa Group",
  Snapdeal: "Snapdeal",
  Others: "Others",
};

export const SUPPLY_TAB: Record<string, string> = {
  Ekart: "Ekart_Revised",
  ATS: "ATS",
  Valmo: "Valmo",
  Shadowfax: "Shadowfax",
  Bluedart: "Bluedart",
  "E-logistics Others": "E-logistics Others",
};

/** Captive networks and the demand players they serve (Data Model rows 243–245). */
export const CAPTIVE: Record<string, string[]> = {
  Ekart: ["Flipkart", "Myntra"],
  ATS: ["Amazon"],
  Valmo: ["Meesho"],
};

export const LATEST_BACKEND = all.months[all.months.length - 1];
