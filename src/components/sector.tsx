import { TrendChart } from "@/components/charts";
import { rangeMonths, type MonthView } from "@/lib/logistics/engine";
import { fmtMn, fmtPct, labelMonth, model, SECTORS } from "@/lib/logistics/model";

export function Sector({ view }: { view: MonthView }) {
  const months = rangeMonths(view.month, 12);
  const rows = months.map((month) => ({
    label: labelMonth(month),
    "Gross transactions": model.sectorGT.Industry?.[month] ?? model.shipmentNumber.gt[month] ?? null,
    "Shipped units": model.sectorSU.Industry?.[month] ?? model.shipmentNumber.su[month] ?? null,
  }));
  const gt = view.run?.sectorGT ?? readSector(model.sectorGT, view.month);
  const su = view.run?.sectorSU ?? readSector(model.sectorSU, view.month);
  const captiveVol = view.supply.filter((s) => s.captive).reduce((sum, s) => sum + (s.value ?? 0), 0);
  const threePl = view.supply.filter((s) => !s.captive && s.name !== "Ecom Express").reduce((sum, s) => sum + (s.value ?? 0), 0);

  return (
    <div className="space-y-4">
      <section className="grid min-w-0 gap-4 lg:grid-cols-3">
        <article className="rounded-lg border border-line bg-raised p-4 lg:col-span-2">
          <p className="font-mono text-xs tracking-wide text-copper">MARKET</p>
          <h2 className="mt-1 text-lg font-semibold">Gross transactions and shipped units</h2>
          <p className="mt-1 text-sm text-muted">
            Industry totals from the all-players sector block. Months under 80 Mn are treated as partial and still plotted so the gap is visible.
          </p>
          <div className="mt-3">
            <TrendChart
              data={rows}
              lines={[
                { key: "Gross transactions", name: "Gross transactions", color: "#1c1915" },
                { key: "Shipped units", name: "Shipped units", color: "#b4532a" },
              ]}
            />
          </div>
        </article>
        <article className="rounded-lg border border-line bg-raised p-4">
          <p className="font-mono text-xs tracking-wide text-copper">ALLOCATION</p>
          <h2 className="mt-1 text-lg font-semibold">Captive and 3PL</h2>
          <dl className="mt-4 space-y-3 text-sm">
            <Row label="Captive networks" value={`${fmtMn(captiveVol)} Mn`} />
            <Row label="3PL named above" value={`${fmtMn(threePl)} Mn`} />
            <Row label="Ecom Express" value={`${fmtMn(view.supply.find((s) => s.name === "Ecom Express")?.value ?? null)} Mn`} />
            <Row label="Demand actual" value={`${fmtMn(view.demandTotal)} Mn`} />
            <Row label="Demand — other teams" value={`${fmtMn(view.demandOther)} Mn`} />
            <Row label="Deviation" value={fmtPct(view.deviationPct, 2)} />
          </dl>
          <div className="mt-4 h-3 overflow-hidden rounded-full bg-ink-soft">
            <div
              className="h-full bg-copper"
              style={{ width: `${captiveVol + threePl > 0 ? (captiveVol / (captiveVol + threePl)) * 100 : 0}%` }}
            />
          </div>
          <p className="mt-2 text-xs text-muted">Copper is captive. The rest of the bar is named 3PL.</p>
        </article>
      </section>

      <section className="grid gap-4 lg:grid-cols-2">
        <SectorTable title="Gross transactions" data={gt} />
        <SectorTable title="Shipped units" data={su} />
      </section>

      <section className="rounded-lg border border-line bg-raised p-4">
        <h2 className="text-lg font-semibold">How the month is built</h2>
        <ol className="mt-3 list-decimal space-y-2 pl-5 text-sm leading-relaxed text-muted">
          <li>Shipped orders (Mn) = gross GMV in INR Cr × (1 − cancellation) / AOV × 10.</li>
          <li>Forward shipments = shipped orders × O2S. O2S is carried from the latest model month and flagged.</li>
          <li>Reverse shipments = gross GMV × (1 − cancellation) × RVP / ASP × 10, with U2R held at 1.</li>
          <li>Demand — other teams is the sum of players included in Demand_Data row 5. Missing players are skipped, not zeroed.</li>
          <li>Ekart = (Flipkart + Myntra) × share. ATS = Amazon × share. Valmo = Meesho × share.</li>
          <li>July'26–Sep'26 workbook SGMV formulas point at early RVP columns. This desk uses same-month cancellation, which is the rule through June'26.</li>
          <li>Deviation = supply total − actual shipments, as a percent of actual. The 0–0.5% band is a check, not a target to force.</li>
        </ol>
      </section>
    </div>
  );
}

function Row({ label, value }: { label: string; value: string }) {
  return (
    <div className="flex items-baseline justify-between gap-3 border-b border-line py-1">
      <dt className="text-muted">{label}</dt>
      <dd className="font-medium">{value}</dd>
    </div>
  );
}

function readSector(block: Record<string, Record<string, number>>, month: string): Record<string, number> | null {
  const out: Record<string, number> = {};
  for (const name of [...SECTORS, "Industry"]) {
    const value = block[name]?.[month];
    if (typeof value === "number") out[name] = value;
  }
  if (!Object.keys(out).length) return null;
  return out;
}

function SectorTable({ title, data }: { title: string; data: Record<string, number> | null }) {
  const industry = data?.Industry ?? null;
  return (
    <article className="rounded-lg border border-line bg-raised p-4">
      <h3 className="font-semibold">{title}</h3>
      {!data ? (
        <p className="mt-3 text-sm text-muted">No sector block for this month.</p>
      ) : (
        <ul className="mt-3 text-sm">
          {[...SECTORS, "Industry"].map((name) => {
            const value = data[name];
            const share = value != null && industry && name !== "Industry" ? value / industry : null;
            return (
              <li key={name} className="flex items-center justify-between gap-3 border-b border-line py-2">
                <span className={name === "Industry" ? "font-semibold" : "text-muted"}>{name}</span>
                <span className="font-medium">
                  {typeof value === "number" ? fmtMn(value) : "—"}
                  {share != null ? <span className="ml-2 text-xs text-muted">{fmtPct(share)}</span> : null}
                </span>
              </li>
            );
          })}
        </ul>
      )}
    </article>
  );
}
