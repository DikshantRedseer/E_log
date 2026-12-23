import type { ReactNode } from "react";
import { TrendChart, Delta } from "@/components/charts";
import { mom, yoy, rangeMonths, type MonthView } from "@/lib/logistics/engine";
import { fmtMn, fmtPct, labelMonth, model, seriesValue, THREE_PL } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";

const COLORS: Record<string, string> = {
  Delhivery: "#b4532a",
  Xpressbees: "#1e6b48",
  Shadowfax: "#1c1915",
  "Blue Dart": "#8a6240",
  Captive: "#c4a484",
  Demand: "#1c1915",
  Supply: "#b4532a",
};

function Card({ kicker, title, children }: { kicker: string; title: string; children: ReactNode }) {
  return (
    <article className="min-w-0 rounded-lg border border-line bg-raised p-4">
      <p className="font-mono text-xs tracking-wide text-copper">{kicker}</p>
      <h2 className="mt-1 text-lg font-semibold">{title}</h2>
      <div className="mt-3">{children}</div>
    </article>
  );
}

export function Dashboard({ view }: { view: MonthView }) {
  const runs = useDesk((s) => s.runs);
  const months = rangeMonths(view.month, 12);
  const demandRows = months.map((month) => {
    const staged = runs[month];
    const actual = staged?.actual ?? seriesValue("Demand total", month) ?? model.shipmentNumber.actual[month] ?? null;
    const other = staged?.demandOther ?? model.shipmentNumber.demandOther[month] ?? null;
    return { label: labelMonth(month), Actual: actual, "Demand other": other };
  });
  const supplyRows = months.map((month) => {
    const staged = runs[month];
    const row: Record<string, string | number | null> = { label: labelMonth(month) };
    if (staged) {
      for (const name of THREE_PL) row[name] = staged.supply[name].value;
      row.Captive = (staged.ekartVol ?? 0) + (staged.atsVol ?? 0) + (staged.valmoVol ?? 0);
    } else {
      for (const name of THREE_PL) row[name] = seriesValue(name, month);
      const ek = seriesValue("Ekart", month);
      const ats = seriesValue("ATS", month) ?? 0;
      const valmo = seriesValue("Valmo", month) ?? 0;
      row.Captive = ek == null ? null : ek + ats + valmo;
    }
    return row;
  });
  const compare = months.map((month) => {
    const staged = runs[month];
    return {
      label: labelMonth(month),
      Demand: staged?.actual ?? seriesValue("Demand total", month) ?? model.shipmentNumber.actual[month] ?? null,
      Supply: staged?.supplyTotal ?? seriesValue("Supply total", month),
    };
  });

  const inside = view.deviationPct != null && view.deviationPct <= 0.005;

  return (
    <div className="grid gap-4 lg:grid-cols-2">
      <Card kicker="01  DEMAND" title="Demand shipments">
        <div className="mb-3 flex flex-wrap gap-6">
          <Metric label="Actual" value={fmtMn(view.demandTotal)} unit="Mn" sub={<Delta value={mom(view, "demand")} />} />
          <Metric
            label="Other teams"
            value={fmtMn(view.demandOther)}
            unit="Mn"
            sub={
              <span className="text-muted">
                YoY <Delta value={yoy(view, "demand")} />
              </span>
            }
          />
        </div>
        <TrendChart
          data={demandRows}
          lines={[
            { key: "Actual", name: "Actual", color: COLORS.Demand },
            { key: "Demand other", name: "Demand other", color: COLORS.Xpressbees },
          ]}
        />
        <ul className="mt-3 grid grid-cols-2 gap-x-4 gap-y-1 text-sm">
          {view.demandPlayers.map((p) => (
            <li key={p.name} className="flex justify-between gap-3 border-b border-line py-1">
              <span className="text-muted">{p.name}</span>
              <span className="font-medium">{fmtMn(p.value)}</span>
            </li>
          ))}
        </ul>
      </Card>

      <Card kicker="02  SUPPLY" title="Supply shipments">
        <div className="mb-3 flex flex-wrap gap-6">
          <Metric label="Supply total" value={fmtMn(view.supplyTotal)} unit="Mn" sub={<Delta value={mom(view, "supply")} />} />
          <Metric
            label="Non-captive pool"
            value={fmtMn(view.nonCaptivePool)}
            unit="Mn"
            sub={<span className="text-muted">After Ekart, ATS, Valmo</span>}
          />
        </div>
        <TrendChart
          data={supplyRows}
          bars={["Delhivery", "Xpressbees", "Shadowfax", "Blue Dart", "Captive"].map((name) => ({
            key: name,
            name,
            color: COLORS[name],
            stack: "s",
          }))}
        />
      </Card>

      <Card kicker="03  RECONCILE" title="Demand versus supply">
        <div className="mb-3 flex flex-wrap items-end justify-between gap-3">
          <Metric
            label="Absolute gap"
            value={fmtMn(view.deviationMn, 2)}
            unit="Mn"
            sub={<span className="text-muted">Supply minus demand actual</span>}
          />
          <div>
            <p className="text-xs text-muted">Deviation</p>
            <p className={`text-2xl font-semibold ${inside ? "text-pine" : view.deviationPct == null ? "text-ink" : "text-brick"}`}>
              {fmtPct(view.deviationPct, 2)}
            </p>
            <p className="text-xs text-muted">{inside ? "Inside 0–0.5%" : "Target band 0–0.5%"}</p>
          </div>
        </div>
        <TrendChart
          data={compare}
          lines={[
            { key: "Demand", name: "Demand", color: COLORS.Demand },
            { key: "Supply", name: "Supply", color: COLORS.Supply },
          ]}
        />
      </Card>

      <Card kicker="04  PLAYERS" title="Player performance">
        <div className="overflow-x-auto">
          <table className="w-full text-left text-sm">
            <thead className="text-xs text-muted">
              <tr>
                <th className="py-2 font-medium">Player</th>
                <th className="py-2 font-medium">Mn</th>
                <th className="py-2 font-medium">MoM</th>
                <th className="py-2 font-medium">YoY</th>
                <th className="py-2 font-medium">Share</th>
                <th className="py-2 font-medium">Source</th>
              </tr>
            </thead>
            <tbody>
              {view.supply.map((row) => {
                const share = row.value != null && view.supplyTotal ? row.value / view.supplyTotal : null;
                const isThree = (THREE_PL as readonly string[]).includes(row.name);
                return (
                  <tr key={row.name} className="border-t border-line">
                    <td className="py-2">{row.name}</td>
                    <td className="py-2 font-medium">{fmtMn(row.value)}</td>
                    <td className="py-2">{isThree ? <Delta value={mom(view, row.name as (typeof THREE_PL)[number])} /> : "—"}</td>
                    <td className="py-2">{isThree ? <Delta value={yoy(view, row.name as (typeof THREE_PL)[number])} /> : "—"}</td>
                    <td className="py-2">{fmtPct(share)}</td>
                    <td className="py-2 capitalize text-muted">{row.origin}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </Card>
    </div>
  );
}

function Metric({ label, value, unit, sub }: { label: string; value: string; unit?: string; sub?: ReactNode }) {
  return (
    <div>
      <p className="text-xs text-muted">{label}</p>
      <p className="text-2xl font-semibold tracking-tight">
        {value} {unit ? <span className="text-base font-medium text-muted">{unit}</span> : null}
      </p>
      <p className="text-xs">{sub}</p>
    </div>
  );
}
