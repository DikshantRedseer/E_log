import type { TimelineRow } from "@/components/client-timeline";
import { metaOf, type XbMonth } from "./data";

/**
 * Client timeline for Xpressbees: (FW per FW-day + RVP per RVP-day) per Dashboard Client.
 * When the previous month had no RVP file (May'26, Jun'26) the change is measured on FW only,
 * so the arrival of RVP data is not read as growth.
 */
export function buildXbTimeline(expert: Record<string, XbMonth>): { months: string[]; rows: TimelineRow[] } {
  const months = Object.keys(expert).sort();
  const names = new Set<string>();
  for (const m of months) {
    for (const k of Object.keys(expert[m].fw)) names.add(k);
    for (const k of Object.keys(expert[m].rvp)) names.add(k);
  }
  const perDay = (e: XbMonth, n: string, fwOnly = false) =>
    (e.fw[n] ?? 0) / (e.fwDays || 1) + (!fwOnly && e.hasRvp ? (e.rvp[n] ?? 0) / (e.rvpDays || 1) : 0);

  const rows: TimelineRow[] = [...names].map((name) => {
    const cells: TimelineRow["cells"] = {};
    months.forEach((m, i) => {
      const e = expert[m];
      const now = perDay(e, name);
      const prevE = i > 0 ? expert[months[i - 1]] : null;
      if (!prevE) {
        cells[m] = { perDay: now, growth: null, status: now > 0 ? "active" : "none" };
        return;
      }
      const fwOnly = !prevE.hasRvp && e.hasRvp;
      const a = perDay(prevE, name, fwOnly);
      const b = perDay(e, name, fwOnly);
      const status = a > 0 && b > 0 ? "active" : a === 0 && b > 0 ? "new" : a > 0 && b === 0 ? "lost" : "none";
      cells[m] = {
        perDay: now,
        growth: status === "active" ? b / a - 1 : null,
        status,
        note: fwOnly ? "change measured on FW only (no RVP file the month before)" : undefined,
      };
    });
    const meta = metaOf(name);
    return { name, group: meta.group, category: meta.category, cells };
  });
  return { months, rows };
}
