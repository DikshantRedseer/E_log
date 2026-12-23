import type { TimelineRow } from "@/components/client-timeline";
import { daysIn } from "@/lib/players/common";
import { CLIENT_LABEL, clientCategory, type ExpertMonth } from "./data";

/**
 * Client timeline for Delhivery: Expert total (Delivered + DTO + RTO) per client group per day.
 * A client missing from a month's data is treated as "no data" (e.g. Jiomart in Jul'25), not as zero.
 */
export function buildDelhiveryTimeline(expert: Record<string, ExpertMonth>): { months: string[]; rows: TimelineRow[] } {
  const months = Object.keys(expert).sort();
  const names = Array.from(new Set(months.flatMap((m) => Object.keys(expert[m]))));
  const rows: TimelineRow[] = names.map((name) => {
    const cells: TimelineRow["cells"] = {};
    let prev: number | null = null;
    for (const m of months) {
      const row = expert[m][name];
      const perDay = row ? row.total / daysIn(m) : null;
      let status: TimelineRow["cells"][string]["status"] = "none";
      let growth: number | null = null;
      if (perDay != null && perDay > 0) {
        if (prev != null && prev > 0) {
          status = "active";
          growth = perDay / prev - 1;
        } else status = prev === 0 ? "new" : "active";
      } else if (perDay === 0 && prev != null && prev > 0) status = "lost";
      cells[m] = { perDay, growth, status };
      prev = perDay;
    }
    return { name: CLIENT_LABEL[name] ?? name, category: clientCategory(name), cells };
  });
  return { months, rows };
}
