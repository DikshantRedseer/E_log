import type { ReactNode } from "react";
import { Delta } from "@/components/charts";
import { DelhiveryWorkspace } from "@/components/delhivery";
import { XpressbeesWorkspace } from "@/components/xpressbees";
import { useXbResults } from "@/lib/xpressbees/store";
import { useDelhiveryResults } from "@/lib/delhivery/store";
import { mom, rangeMonths, viewMonth, yoy, type MonthView } from "@/lib/logistics/engine";
import { fmtMn, fmtPct, labelMonth, seriesValue, THREE_PL, type ThreePl } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";

const NOTES: Record<ThreePl, { title: string; body: string }> = {
  Delhivery: {
    title: "Meesho is the cited relationship",
    body: "Meesho is the demand account called out for Delhivery. Valmo already books Meesho’s captive share, so any Delhivery volume sits in what remains. The workbook does not give Delhivery’s percent of Meesho, and this desk does not invent one.",
  },
  Xpressbees: {
    title: "No fixed client share in the model",
    body: "Xpressbees is held as an expert anchor when a figure is supplied. Client mix, contract moves, and RSC are not in the sheets, so they stay blank rather than estimated.",
  },
  Shadowfax: {
    title: "Provisional only when you assign the residual",
    body: "Shadowfax is not an expert-locked series. A residual split uses last month’s mix with Blue Dart and is labelled provisional. It is not evidence of a client win or loss.",
  },
  "Blue Dart": {
    title: "Same residual rule as Shadowfax",
    body: "Blue Dart takes the other side of that residual only if you run the split. Higher-AOV lanes are not modelled here — the sheets do not support a separate yield.",
  },
};

export function Players({ view }: { view: MonthView }) {
  const player = useDesk((s) => s.player);
  const setPlayer = useDesk((s) => s.setPlayer);
  const slot = view.supply.find((s) => s.name === player);
  const share = slot?.value != null && view.supplyTotal ? slot.value / view.supplyTotal : null;
  const poolShare = slot?.value != null && view.nonCaptivePool ? slot.value / view.nonCaptivePool : null;
  const months = rangeMonths(view.month, 8);
  const delhivery = useDelhiveryResults()[view.month];
  const delhiveryOut = delhivery?.ok ? delhivery.result.total : null;
  const xb = useXbResults()[view.month];
  const xbOut = xb?.ok ? xb.result.total : null;

  return (
    <div className="grid min-w-0 gap-4 lg:grid-cols-[16rem_1fr]">
      <div className="flex gap-2 overflow-x-auto lg:flex-col lg:self-start">
        {THREE_PL.map((name) => {
          const base = view.supply.find((s) => s.name === name);
          const row =
            name === "Delhivery" && delhiveryOut != null
              ? { value: delhiveryOut, origin: "expert automation" }
              : name === "Xpressbees" && xbOut != null
                ? { value: xbOut, origin: "expert automation" }
                : base;
          const active = name === player;
          return (
            <button
              key={name}
              type="button"
              onClick={() => setPlayer(name)}
              className={`min-w-40 rounded-lg border px-3 py-3 text-left lg:min-w-0 ${active ? "border-ink bg-ink text-on-copper" : "border-line bg-raised"}`}
            >
              <span className="block text-sm font-semibold">{name}</span>
              <span className={`mt-1 block text-xs ${active ? "text-copper-soft" : "text-muted"}`}>
                {fmtMn(row?.value)} Mn · {row?.origin}
              </span>
            </button>
          );
        })}
      </div>

      {player === "Delhivery" ? (
        <DelhiveryWorkspace month={view.month} />
      ) : player === "Xpressbees" ? (
        <XpressbeesWorkspace month={view.month} />
      ) : (
      <div className="min-w-0 space-y-4">
        <section className="rounded-lg border border-line bg-raised p-4">
          <div className="flex flex-wrap items-start justify-between gap-3">
            <div>
              <p className="font-mono text-xs tracking-wide text-copper">{labelMonth(view.month)}</p>
              <h2 className="text-2xl font-semibold">{player}</h2>
              <p className="mt-1 max-w-xl text-sm text-muted">{NOTES[player].title}. {NOTES[player].body}</p>
            </div>
            <p className="rounded-full bg-ink-soft px-3 py-1 text-xs capitalize text-ink">{slot?.origin ?? "pending"}</p>
          </div>
          <dl className="mt-4 grid grid-cols-2 gap-4 sm:grid-cols-4">
            <Stat label="Shipments" value={`${fmtMn(slot?.value ?? null)} Mn`} />
            <Stat label="MoM" value={<Delta value={mom(view, player)} />} />
            <Stat label="YoY" value={<Delta value={yoy(view, player)} />} />
            <Stat label="Share of supply" value={fmtPct(share)} />
            <Stat label="Share of non-captive" value={fmtPct(poolShare)} />
            <Stat label="Market deviation" value={fmtPct(view.deviationPct, 2)} />
          </dl>
        </section>

        <section className="rounded-lg border border-line bg-raised p-4">
          <h3 className="font-semibold">Alongside Meesho demand</h3>
          <p className="mt-1 text-sm text-muted">
            Co-movement is shown so you can judge the relationship. It is not a forecast coefficient.
          </p>
          <div className="mt-3 overflow-x-auto">
            <table className="w-full text-left text-sm">
              <thead className="text-xs text-muted">
                <tr>
                  <th className="py-2 font-medium">Month</th>
                  <th className="py-2 font-medium">{player}</th>
                  <th className="py-2 font-medium">MoM</th>
                  <th className="py-2 font-medium">Meesho</th>
                  <th className="py-2 font-medium">Meesho MoM</th>
                </tr>
              </thead>
              <tbody>
                {months.map((month, i) => {
                  const current = viewMonth(month, month === view.month ? view.run : null);
                  const prev = i > 0 ? viewMonth(months[i - 1], null) : null;
                  const value = current.supply.find((s) => s.name === player)?.value ?? null;
                  const prevValue = prev?.supply.find((s) => s.name === player)?.value ?? seriesValue(player, months[i - 1] ?? "");
                  const meesho = current.demandPlayers.find((p) => p.name === "Meesho")?.value ?? null;
                  const prevMeesho = prev?.demandPlayers.find((p) => p.name === "Meesho")?.value ?? null;
                  const playerMom = i === 0 ? null : value != null && prevValue ? value / prevValue - 1 : null;
                  const meeshoMom = i === 0 ? null : meesho != null && prevMeesho ? meesho / prevMeesho - 1 : null;
                  return (
                    <tr key={month} className="border-t border-line">
                      <td className="py-2">{labelMonth(month)}</td>
                      <td className="py-2 font-medium">{fmtMn(value)}</td>
                      <td className="py-2"><Delta value={playerMom} /></td>
                      <td className="py-2">{fmtMn(meesho)}</td>
                      <td className="py-2"><Delta value={meeshoMom} /></td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </section>

        <section className="grid gap-4 md:grid-cols-2">
          <article className="rounded-lg border border-line bg-raised p-4">
            <h3 className="font-semibold">Captive shares in view</h3>
            <p className="mt-1 text-sm text-muted">These networks are not part of {player}. They explain what is already removed before the 3PL pool.</p>
            <ul className="mt-3 space-y-2 text-sm">
              <li className="flex justify-between border-b border-line py-1"><span>Ekart · Flipkart + Myntra</span><span>{fmtPct(view.captive.ekart, 2)}</span></li>
              <li className="flex justify-between border-b border-line py-1"><span>ATS · Amazon</span><span>{fmtPct(view.captive.ats, 2)}</span></li>
              <li className="flex justify-between border-b border-line py-1"><span>Valmo · Meesho</span><span>{fmtPct(view.captive.valmo, 2)}</span></li>
            </ul>
          </article>
          <article className="rounded-lg border border-dashed border-clay bg-copper-soft p-4">
            <h3 className="font-semibold">RSC — pending</h3>
            <p className="mt-2 text-sm leading-relaxed text-ink">
              Delhivery and Xpressbees RSC fields are reserved. The expert method has not been provided, so no RSC shipments, yield, or adjustment are calculated.
            </p>
            <dl className="mt-3 space-y-2 text-sm">
              <div className="flex justify-between"><dt>RSC shipments</dt><dd>Pending methodology</dd></div>
              <div className="flex justify-between"><dt>RSC yield</dt><dd>Pending methodology</dd></div>
              <div className="flex justify-between"><dt>Apply to anchor</dt><dd>Not applied</dd></div>
            </dl>
          </article>
        </section>
      </div>
      )}
    </div>
  );
}

function Stat({ label, value }: { label: string; value: ReactNode }) {
  return (
    <div>
      <dt className="text-xs text-muted">{label}</dt>
      <dd className="mt-1 text-lg font-semibold">{value}</dd>
    </div>
  );
}
