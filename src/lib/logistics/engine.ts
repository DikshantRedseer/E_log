import {
  DEMAND_PLAYERS,
  THREE_PL,
  canon,
  fmtMn,
  fmtPct,
  growth,
  labelMonth,
  latestO2s,
  latestShare,
  model,
  rollupPlayer,
  seriesValue,
  shiftMonth,
  type CompanyMeta,
  type Flag,
  type Origin,
  type ThreePl,
} from "./model";

export interface ParsedPlayer {
  name: string;
  gmvCr: number | null;
  aovInr: number | null;
  aspInr: number | null;
  cancel: number | null;
  rvp: number | null;
  /** RTO % of the player (input row "RTO"), when the file has it. */
  rto?: number | null;
}

export interface ParsedUpload {
  fileName: string;
  sheet: string;
  detectedMonth: string | null;
  players: ParsedPlayer[];
  actualTotalShipments: number | null;
  demandPlayerShipments: Record<string, number>;
  sectorGT: Record<string, number> | null;
  sectorSU: Record<string, number> | null;
  warnings: string[];
}

export interface CompanyResult {
  name: string;
  sector: string | null;
  included: boolean;
  matched: boolean;
  gmvCr: number | null;
  aovInr: number | null;
  aspInr: number | null;
  cancel: number | null;
  rvp: number | null;
  o2s: number | null;
  o2sFrom: string | null;
  u2r: number;
  shippedOrders: number | null;
  fwd: number | null;
  rev: number | null;
  total: number | null;
  notes: string[];
}

export interface SupplySlot {
  value: number | null;
  origin: Origin;
}

export interface MonthRun {
  month: string;
  sourceFile: string;
  sourceSheet: string;
  createdAt: string;
  companies: CompanyResult[];
  unmatchedInput: string[];
  demandOther: number | null;
  named: Record<string, number | null>;
  othersBottomUp: number | null;
  actual: number | null;
  actualOrigin: Origin;
  ratioSuggestion: number | null;
  captive: { ekart: number; ats: number; valmo: number; origin: Origin };
  supply: Record<ThreePl, SupplySlot>;
  ecom: number;
  ekartVol: number | null;
  atsVol: number | null;
  valmoVol: number | null;
  supplyTotal: number | null;
  supplyComplete: boolean;
  nonCaptivePool: number | null;
  unallocated: number | null;
  deviationMn: number | null;
  deviationPct: number | null;
  demandBasis: number | null;
  sectorGT: Record<string, number> | null;
  sectorSU: Record<string, number> | null;
  flags: Flag[];
  audit: { field: string; detail: string }[];
}

function asPct(value: number | null): { value: number | null; scaled: boolean } {
  if (value == null) return { value: null, scaled: false };
  if (value > 1.5) return { value: value / 100, scaled: true };
  return { value, scaled: false };
}

function computeOne(meta: CompanyMeta, input: ParsedPlayer | undefined, month: string): CompanyResult {
  const notes: string[] = [];
  const base = {
    name: meta.name,
    sector: meta.sector,
    included: true,
    matched: Boolean(input),
    gmvCr: input?.gmvCr ?? null,
    aovInr: input?.aovInr ?? null,
    aspInr: input?.aspInr ?? null,
    cancel: null as number | null,
    rvp: null as number | null,
    o2s: null as number | null,
    o2sFrom: null as string | null,
    u2r: 1,
    shippedOrders: null as number | null,
    fwd: null as number | null,
    rev: null as number | null,
    total: null as number | null,
    notes,
  };
  if (!input) {
    notes.push("Missing from the upload. Left out of the total — not filled with zero.");
    return base;
  }
  const cancel = asPct(input.cancel);
  const rvp = asPct(input.rvp);
  base.cancel = cancel.value;
  base.rvp = rvp.value;
  if (cancel.scaled) notes.push("Cancellation looked like a whole percent and was divided by 100.");
  if (rvp.scaled) notes.push("RVP looked like a whole percent and was divided by 100.");
  if (base.cancel != null && (base.cancel < 0 || base.cancel > 0.8)) {
    notes.push("Cancellation is outside 0–80%. Check the unit.");
  }
  if (base.rvp != null && (base.rvp < 0 || base.rvp > 0.6)) {
    notes.push("RVP is outside 0–60%. Check the unit.");
  }

  const o2s = latestO2s(meta, month);
  if (!o2s) {
    notes.push("No O2S history. Forward shipments were not calculated.");
  } else {
    base.o2s = o2s.value;
    base.o2sFrom = o2s.month;
    if (o2s.month !== month) {
      notes.push(`O2S carried from ${labelMonth(o2s.month)} (${o2s.value.toFixed(3)}).`);
    }
    if (o2s.value < 0.8 || o2s.value > 2.5) notes.push("O2S is outside the usual 0.8–2.5 range.");
  }

  const gmv = base.gmvCr;
  const aov = base.aovInr;
  const asp = base.aspInr;
  if (gmv == null) notes.push("Gross GMV missing.");
  if (aov == null || aov === 0) notes.push("AOV missing.");
  if (base.cancel == null) notes.push("Cancellation missing.");
  if (base.rvp == null) notes.push("RVP missing.");
  if (asp == null || asp === 0) notes.push("ASP missing.");

  if (gmv != null && aov != null && aov !== 0 && base.cancel != null) {
    base.shippedOrders = ((gmv * (1 - base.cancel)) / aov) * 10;
  }
  if (base.shippedOrders != null && base.o2s != null) {
    base.fwd = base.shippedOrders * base.o2s;
  }
  if (gmv != null && base.cancel != null && base.rvp != null && asp != null && asp !== 0) {
    const sgmvOverAsp = (gmv * (1 - base.cancel) * base.rvp) / asp;
    base.rev = (sgmvOverAsp * 10) / base.u2r;
  }
  if (base.fwd != null && base.rev != null) base.total = base.fwd + base.rev;
  else if (base.fwd != null && base.rev == null) {
    notes.push("Reverse shipments incomplete, so this player is excluded from the total.");
  }
  return base;
}

function trailingRatio(month: string): number | null {
  const ratios: number[] = [];
  for (let i = 1; i <= 6 && ratios.length < 3; i++) {
    const k = shiftMonth(month, -i);
    const actual = model.shipmentNumber.actual[k];
    const other = model.shipmentNumber.demandOther[k];
    if (typeof actual === "number" && typeof other === "number" && other !== 0) {
      ratios.push(actual / other);
    }
  }
  if (!ratios.length) return null;
  return ratios.reduce((s, n) => s + n, 0) / ratios.length;
}

function lastThreePl(month: string): Record<ThreePl, number | null> {
  const out = {} as Record<ThreePl, number | null>;
  for (const name of THREE_PL) {
    let value: number | null = null;
    for (let i = 1; i <= 6; i++) {
      const v = seriesValue(name, shiftMonth(month, -i));
      if (v != null) {
        value = v;
        break;
      }
    }
    out[name] = value;
  }
  return out;
}

export function blankSupply(): Record<ThreePl, SupplySlot> {
  return {
    Delhivery: { value: null, origin: "pending" },
    Xpressbees: { value: null, origin: "pending" },
    Shadowfax: { value: null, origin: "pending" },
    "Blue Dart": { value: null, origin: "pending" },
  };
}

export function createRun(upload: ParsedUpload, month: string): MonthRun {
  const byCanon = new Map(upload.players.map((p) => [canon(p.name), p]));
  const used = new Set<string>();
  const companies = model.companies.map((meta) => {
    const input = byCanon.get(canon(meta.name));
    if (input) used.add(canon(meta.name));
    return computeOne(meta, input, month);
  });
  const unmatchedInput = upload.players
    .map((p) => p.name)
    .filter((name) => !model.companies.some((c) => canon(c.name) === canon(name)));

  const named: Record<string, number | null> = {};
  for (const player of DEMAND_PLAYERS) named[player] = player === "Others" ? null : 0;
  let demandOther = 0;
  let missingBlock = false;
  for (const company of companies) {
    const key = rollupPlayer(company.name);
    if (company.total == null) {
      if (!company.matched || company.notes.some((n) => n.startsWith("Missing"))) missingBlock = true;
      continue;
    }
    demandOther += company.total;
    if (key === "other") continue;
    named[key] = (named[key] ?? 0) + company.total;
  }
  const namedSum = DEMAND_PLAYERS.filter((p) => p !== "Others").reduce((s, p) => s + (named[p] ?? 0), 0);
  const othersBottomUp = demandOther - namedSum;
  named.Others = othersBottomUp;

  const ekart = latestShare("Ekart share", month) ?? seriesValue("Ekart share", shiftMonth(month, -1));
  const ats = latestShare("ATS share", month) ?? seriesValue("ATS share", shiftMonth(month, -1));
  const valmo = latestShare("Valmo share", month) ?? seriesValue("Valmo share", shiftMonth(month, -1));

  const ratio = trailingRatio(month);
  const suggestion = ratio != null ? demandOther * ratio : null;

  const audit = [
    { field: "Source", detail: `${upload.fileName} · ${upload.sheet}` },
    { field: "Target month", detail: labelMonth(month) },
    {
      field: "Demand-other teams",
      detail:
        "Sum of included players. Total shipments = forward (shipped orders × O2S) + reverse ((GMV × (1−cancel) × RVP / ASP) × 10 / U2R).",
    },
    {
      field: "Cancellation alignment",
      detail:
        "Same-month cancellation is used. Workbook SGMV formulas for July'26–Sep'26 point at RVP Jan'24–Mar'24 after column HZ. That drift is not copied.",
    },
    {
      field: "Expert anchors",
      detail: "Delhivery and Xpressbees are empty until you enter expert figures or explicitly carry a provisional value. RSC is not calculated.",
    },
    ...upload.warnings.map((w) => ({ field: "Upload", detail: w })),
    ...unmatchedInput.map((name) => ({ field: "Unmatched player", detail: name })),
  ];

  const flags: Flag[] = [...upload.warnings.map((text) => ({ level: "warn" as const, text }))];
  if (unmatchedInput.length) {
    flags.push({
      level: "warn",
      text: `${unmatchedInput.length} uploaded player${unmatchedInput.length === 1 ? "" : "s"} did not match the demand list and were not added.`,
    });
  }
  const missing = companies.filter((c) => c.total == null);
  if (missing.length) {
    flags.push({
      level: missingBlock ? "block" : "warn",
      text: `${missing.length} included players have no shipment total. They are excluded, not zeroed. Demand-other is therefore partial.`,
    });
  }
  flags.push({
    level: "info",
    text: "Captive shares are carried from the latest prior month. They are not automatically increased.",
  });
  flags.push({
    level: "block",
    text: "Actual shipments (Shipment Number, Actual row) are not confirmed. Deviation is withheld until you enter or accept a figure.",
  });
  flags.push({
    level: "block",
    text: "Delhivery and Xpressbees expert anchors are empty. RSC stays pending until you provide that methodology.",
  });

  const run: MonthRun = {
    month,
    sourceFile: upload.fileName,
    sourceSheet: upload.sheet,
    createdAt: new Date().toISOString(),
    companies,
    unmatchedInput,
    demandOther,
    named,
    othersBottomUp,
    actual: null,
    actualOrigin: "pending",
    ratioSuggestion: suggestion,
    captive: {
      ekart: ekart ?? 0.85,
      ats: ats ?? 0.9,
      valmo: valmo ?? 0.5,
      origin: "carried",
    },
    supply: blankSupply(),
    ecom: 0,
    ekartVol: null,
    atsVol: null,
    valmoVol: null,
    supplyTotal: null,
    supplyComplete: false,
    nonCaptivePool: null,
    unallocated: null,
    deviationMn: null,
    deviationPct: null,
    demandBasis: null,
    sectorGT: upload.sectorGT,
    sectorSU: upload.sectorSU,
    flags,
    audit,
  };
  return derive(run);
}

export function derive(run: MonthRun): MonthRun {
  const flipkart = run.named.Flipkart;
  const myntra = run.named.Myntra;
  const amazon = run.named.Amazon;
  const meesho = run.named.Meesho;
  const ekartVol =
    flipkart != null && myntra != null ? (flipkart + myntra) * run.captive.ekart : null;
  const atsVol = amazon != null ? amazon * run.captive.ats : null;
  const valmoVol = meesho != null ? meesho * run.captive.valmo : null;

  const demandBasis = run.actual;
  const pool =
    demandBasis != null && ekartVol != null && atsVol != null && valmoVol != null
      ? demandBasis - ekartVol - atsVol - valmoVol - run.ecom
      : null;

  let allocated = 0;
  let pending = false;
  for (const name of THREE_PL) {
    const slot = run.supply[name];
    if (slot.value == null) pending = true;
    else allocated += slot.value;
  }
  const supplyKnown =
    (ekartVol ?? 0) + (atsVol ?? 0) + (valmoVol ?? 0) + run.ecom + allocated;
  const supplyComplete = !pending && ekartVol != null && atsVol != null && valmoVol != null;
  const supplyTotal = supplyComplete ? supplyKnown : null;
  const unallocated = pool != null ? pool - allocated : null;
  const deviationMn = supplyTotal != null && demandBasis != null ? supplyTotal - demandBasis : null;
  const deviationPct =
    deviationMn != null && demandBasis != null && demandBasis !== 0
      ? Math.abs(deviationMn) / demandBasis
      : null;

  const flags: Flag[] = run.flags.filter((f) => {
    const t = f.text;
    return !(
      t.startsWith("Actual shipments") ||
      t.includes("expert anchor") ||
      t.includes("is provisional") ||
      t.startsWith("Deviation ") ||
      t.startsWith("Unallocated")
    );
  });

  if (run.actual == null) {
    flags.push({
      level: "block",
      text: "Actual shipments (Shipment Number, Actual row) are not confirmed. Deviation is withheld until you enter or accept a figure.",
    });
  } else if (run.actualOrigin !== "entered" && run.actualOrigin !== "workbook") {
    flags.push({
      level: "warn",
      text: `Actual shipments are ${run.actualOrigin === "provisional" ? "a ratio estimate" : run.actualOrigin}, not a reported actual.`,
    });
  }

  const expertPending = (["Delhivery", "Xpressbees"] as const).filter(
    (n) => run.supply[n].origin === "pending" || run.supply[n].value == null,
  );
  if (expertPending.length) {
    flags.push({
      level: "block",
      text: `${expertPending.join(" and ")} expert anchor${expertPending.length > 1 ? "s are" : " is"} empty. RSC stays pending until you provide that methodology.`,
    });
  }
  for (const name of THREE_PL) {
    if (run.supply[name].origin === "provisional" && run.supply[name].value != null) {
      flags.push({
        level: "warn",
        text: `${name} is provisional, not an expert or reported figure.`,
      });
    }
  }
  if (unallocated != null && Math.abs(unallocated) > 0.5) {
    flags.push({
      level: "warn",
      text: `Unallocated non-captive pool is ${fmtMn(unallocated)} Mn. It is not forced into a player.`,
    });
  }
  if (deviationPct != null) {
    const inside = deviationPct <= 0.005;
    flags.push({
      level: inside ? "info" : "warn",
      text: inside
        ? `Deviation ${fmtPct(deviationPct, 2)} is inside the 0–0.5% band (${fmtMn(deviationMn, 2)} Mn).`
        : `Deviation ${fmtPct(deviationPct, 2)} is outside the 0–0.5% band (${fmtMn(deviationMn, 2)} Mn). Expert anchors were not adjusted to force it in.`,
    });
  }

  return {
    ...run,
    ekartVol,
    atsVol,
    valmoVol,
    supplyTotal,
    supplyComplete,
    nonCaptivePool: pool,
    unallocated,
    deviationMn,
    deviationPct,
    demandBasis,
    flags,
  };
}

export function carryExperts(run: MonthRun): MonthRun {
  const last = lastThreePl(run.month);
  const supply = { ...run.supply };
  for (const name of ["Delhivery", "Xpressbees"] as const) {
    if (supply[name].origin === "expert") continue;
    supply[name] = { value: last[name], origin: last[name] == null ? "pending" : "provisional" };
  }
  return derive({ ...run, supply });
}

export function splitResidual(run: MonthRun): MonthRun {
  const derived = derive(run);
  const dl = derived.supply.Delhivery.value;
  const xb = derived.supply.Xpressbees.value;
  if (derived.nonCaptivePool == null || dl == null || xb == null) return derived;
  const supply = { ...derived.supply };
  const last = lastThreePl(run.month);
  const sfx = last.Shadowfax ?? 0;
  const bd = last["Blue Dart"] ?? 0;
  const denom = sfx + bd;
  const residual = derived.nonCaptivePool - dl - xb;
  if (denom <= 0) return derived;
  supply.Shadowfax = { value: residual * (sfx / denom), origin: "provisional" };
  supply["Blue Dart"] = { value: residual * (bd / denom), origin: "provisional" };
  return derive({ ...derived, supply });
}

export interface PlayerPoint {
  name: string;
  value: number | null;
  origin: string;
  captive: boolean;
}

export interface MonthView {
  month: string;
  staged: boolean;
  demandPlayers: { name: string; value: number | null }[];
  demandTotal: number | null;
  demandOther: number | null;
  supply: PlayerPoint[];
  supplyTotal: number | null;
  deviationMn: number | null;
  deviationPct: number | null;
  captive: { ekart: number | null; ats: number | null; valmo: number | null };
  nonCaptivePool: number | null;
  flags: Flag[];
  run: MonthRun | null;
}

export function viewMonth(month: string, run: MonthRun | null): MonthView {
  if (run && run.month === month) {
    const supply: PlayerPoint[] = [
      ...THREE_PL.map((name) => ({
        name,
        value: run.supply[name].value,
        origin: run.supply[name].origin,
        captive: false,
      })),
      { name: "Ekart", value: run.ekartVol, origin: "computed", captive: true },
      { name: "ATS", value: run.atsVol, origin: "computed", captive: true },
      { name: "Valmo", value: run.valmoVol, origin: "computed", captive: true },
      { name: "Ecom Express", value: run.ecom, origin: "workbook", captive: false },
    ];
    return {
      month,
      staged: true,
      demandPlayers: DEMAND_PLAYERS.map((name) => ({ name, value: run.named[name] ?? null })),
      demandTotal: run.actual,
      demandOther: run.demandOther,
      supply,
      supplyTotal: run.supplyTotal,
      deviationMn: run.deviationMn,
      deviationPct: run.deviationPct,
      captive: { ekart: run.captive.ekart, ats: run.captive.ats, valmo: run.captive.valmo },
      nonCaptivePool: run.nonCaptivePool,
      flags: run.flags,
      run,
    };
  }

  const demandTotal = seriesValue("Demand total", month) ?? model.shipmentNumber.actual[month] ?? null;
  const supplyTotal = seriesValue("Supply total", month);
  const deviationMn =
    seriesValue("Deviation", month) ??
    (supplyTotal != null && demandTotal != null ? supplyTotal - demandTotal : null);
  const deviationPct =
    deviationMn != null && demandTotal != null && demandTotal !== 0
      ? Math.abs(deviationMn) / demandTotal
      : null;
  const ekart = seriesValue("Ekart", month);
  const ats = seriesValue("ATS", month);
  const valmo = seriesValue("Valmo", month);
  const ecom = seriesValue("Ecom Express", month) ?? 0;
  const pool =
    demandTotal != null && ekart != null && ats != null && valmo != null
      ? demandTotal - ekart - ats - valmo - ecom
      : null;

  return {
    month,
    staged: false,
    demandPlayers: DEMAND_PLAYERS.map((name) => ({ name, value: seriesValue(name, month) })),
    demandTotal,
    demandOther: model.shipmentNumber.demandOther[month] ?? null,
    supply: [
      ...THREE_PL.map((name) => ({
        name,
        value: seriesValue(name, month),
        origin: name === "Delhivery" || name === "Xpressbees" ? "expert" : "workbook",
        captive: false,
      })),
      { name: "Ekart", value: ekart, origin: "computed", captive: true },
      { name: "ATS", value: ats, origin: "computed", captive: true },
      { name: "Valmo", value: valmo, origin: "computed", captive: true },
      { name: "Ecom Express", value: ecom, origin: "workbook", captive: false },
    ],
    supplyTotal,
    deviationMn,
    deviationPct,
    captive: {
      ekart: seriesValue("Ekart share", month),
      ats: seriesValue("ATS share", month),
      valmo: seriesValue("Valmo share", month),
    },
    nonCaptivePool: pool,
    flags: [
      {
        level: "info",
        text: "Showing the master model as stored. Upload a demand file to stage a new calculation for this month.",
      },
    ],
    run: null,
  };
}

export function mom(view: MonthView, field: "demand" | "supply" | ThreePl): number | null {
  const prev = shiftMonth(view.month, -1);
  const prevView = viewMonth(prev, null);
  const cur =
    field === "demand"
      ? view.demandTotal
      : field === "supply"
        ? view.supplyTotal
        : (view.supply.find((s) => s.name === field)?.value ?? null);
  const base =
    field === "demand"
      ? prevView.demandTotal
      : field === "supply"
        ? prevView.supplyTotal
        : (prevView.supply.find((s) => s.name === field)?.value ?? null);
  return growth(cur, base);
}

export function yoy(view: MonthView, field: "demand" | "supply" | ThreePl): number | null {
  const prev = shiftMonth(view.month, -12);
  const prevView = viewMonth(prev, null);
  const cur =
    field === "demand"
      ? view.demandTotal
      : field === "supply"
        ? view.supplyTotal
        : (view.supply.find((s) => s.name === field)?.value ?? null);
  const base =
    field === "demand"
      ? prevView.demandTotal
      : field === "supply"
        ? prevView.supplyTotal
        : (prevView.supply.find((s) => s.name === field)?.value ?? null);
  return growth(cur, base);
}

export function rangeMonths(end: string, count: number): string[] {
  const out: string[] = [];
  for (let i = count - 1; i >= 0; i--) out.push(shiftMonth(end, -i));
  return out;
}
