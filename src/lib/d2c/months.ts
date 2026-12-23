import { nonEcomKind } from "@/lib/sxd/classify";

/**
 * New Delhivery months for the D2C Analysis tab, built from an uploaded raw Expert file.
 * Same account -> player rules as the Dec'25-Oct'26 build (05_Scripts/python/d2c_dashboard):
 *   1. account seen Dec'25-Oct'26 -> the player it was mapped to then
 *   2. otherwise name key matches exactly one dashboard player, or a family alias
 *   3. otherwise < 500 forward shipments -> "Small sellers - Others (Unclassified)", else its own cleaned name (Others / Unclassified)
 * Stored in localStorage; the dashboard page (public/d2c/index.html) appends months after its last built-in month.
 */
export const D2C_STORAGE_KEY = "cartway-d2c-months-v1";

export interface D2cMonth {
  fileName: string;
  uploadedAt: string;
  /** [player, forward shipments, RTO, client type index into CLIENT_TYPES] */
  rows: [string, number, number, number][];
  total: number;
  /** Share of forward shipments by how the account was placed. */
  how: Record<string, number>;
}

interface AccountMap {
  known: Record<string, string>;
  players: string[];
  family: Record<string, string>;
  mix: Record<string, number>;
  othersSmall: string;
  threshold: number;
}

let mapPromise: Promise<AccountMap> | null = null;
function loadMap(): Promise<AccountMap> {
  mapPromise ??= fetch("/d2c/account_map.json").then((r) => {
    if (!r.ok) throw new Error("D2C account map not found");
    return r.json() as Promise<AccountMap>;
  });
  return mapPromise;
}

const alnum = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, "");
const STRIP =
  /\b(SURFACE|EXPRESS|B2C|C2C|B2B|FRANCHISE|SMALL|HEAVY|AIR|LARGE|E2E|SB|CONSOL|REVERSE|RVP|WH|FWD|PVT|LTD|PRIVATE|LIMITED|QC|COD|PREPAID|NEW)\b/gi;

function keys(acc: string): string[] {
  const a = acc.trim();
  const ks: string[] = [];
  const m = /^[0-9a-f]{6}-(.*)-do$/i.exec(a);
  if (m) {
    ks.push(alnum(m[1]).slice(0, 20), alnum(m[1]));
  }
  const b = a.replace(STRIP, " ").replace(/\b\d+[A-Z]*\b/g, " ");
  ks.push(alnum(b), alnum(a));
  return [...new Set(ks)].filter(Boolean);
}

/** Same order as DATA.segments in the dashboard (05_Scripts/python/d2c_dashboard/d2c_segments.py). */
export const CLIENT_TYPES = ["B2C e-commerce", "B2B", "Franchise / C2C", "Logistics / 3PL", "BFSI"] as const;
function clientType(account: string, clCat: string): number {
  const k = nonEcomKind(account, clCat);
  if (k === "BFSI") return 4;
  if (k === "Logistics / 3PL") return 3;
  if (k === "Franchise / C2C") return 2;
  if (k === "B2B" || /\bB2B\b/i.test(account)) return 1;
  return 0;
}

export async function buildD2cMonth(accounts: Record<string, [number, number, string]>, fileName: string): Promise<D2cMonth> {
  const map = await loadMap();
  const pkey = new Map<string, string[]>();
  for (const n of map.players) {
    const k = alnum(n);
    pkey.set(k, [...(pkey.get(k) ?? []), n]);
  }
  const fam = Object.entries(map.family).map(([n, rx]) => [new RegExp(rx, "i"), n] as const);
  const byName = (a: string): string | null => {
    for (const k of keys(a)) {
      const c = pkey.get(k);
      if (c?.length === 1) return c[0];
    }
    for (const [rx, n] of fam) if (rx.test(a)) return n;
    return null;
  };

  const agg = new Map<string, [number, number]>();
  const how: Record<string, number> = {};
  const put = (p: string, f: number, r: number) => {
    const g = agg.get(`${p}\u0000${t}`) ?? [0, 0];
    g[0] += f;
    g[1] += r;
    agg.set(`${p}\u0000${t}`, g);
  };
  let t = 0;
  let total = 0;
  for (const [a, [fwd, rto, cat]] of Object.entries(accounts)) {
    if (fwd === 0 && !rto) continue;
    t = clientType(a, cat);
    total += fwd;
    let p: string | null = map.known[a] ?? null;
    let label = "seen Dec'25-Oct'26";
    if (p == null) {
      p = byName(a);
      label = "name / family rule";
    }
    if (p == null) {
      if (fwd < map.threshold) {
        p = map.othersSmall;
        label = "new account < 500 -> small sellers";
      } else {
        const k = keys(a)[0];
        p = k ? k.slice(0, 20).charAt(0).toUpperCase() + k.slice(1, 20) : a;
        label = "new account -> own name";
      }
    }
    how[label] = (how[label] ?? 0) + fwd;
    if (p === "__mix__") {
      for (const [bp, sh] of Object.entries(map.mix)) put(bp, fwd * sh, rto * sh);
    } else put(p, fwd, rto);
  }

  // integer rounding that keeps the month total exact
  const ints = [...agg.entries()].map(([p, [f, r]]) => ({ p, f: Math.floor(f), r: Math.floor(r), frac: f % 1 }));
  let short = total - ints.reduce((s, x) => s + x.f, 0);
  for (const x of [...ints].sort((u, v) => v.frac - u.frac)) {
    if (short <= 0) break;
    x.f += 1;
    short -= 1;
  }
  const rows = ints
    .filter((x) => x.f || x.r)
    .map((x) => {
      const [p, ty] = x.p.split("\u0000");
      return [p, x.f, x.r, Number(ty)] as [string, number, number, number];
    });
  return {
    fileName,
    uploadedAt: new Date().toISOString(),
    rows,
    total,
    how: Object.fromEntries(Object.entries(how).map(([k, v]) => [k, total ? v / total : 0])),
  };
}

export function readD2cMonths(): Record<string, D2cMonth> {
  try {
    return JSON.parse(localStorage.getItem(D2C_STORAGE_KEY) ?? "{}") as Record<string, D2cMonth>;
  } catch {
    return {};
  }
}

export function saveD2cMonth(month: string, data: D2cMonth) {
  try {
    localStorage.setItem(D2C_STORAGE_KEY, JSON.stringify({ ...readD2cMonths(), [month]: data }));
  } catch {
    /* storage full or blocked: D2C tab just won't show the month */
  }
}

export function removeD2cMonth(month: string) {
  try {
    const all = readD2cMonths();
    delete all[month];
    localStorage.setItem(D2C_STORAGE_KEY, JSON.stringify(all));
  } catch {
    /* ignore */
  }
}

/** Last month built into the D2C dashboard; uploaded months after it are added there. */
export const D2C_LAST_BUILT_MONTH = "2026-11";
