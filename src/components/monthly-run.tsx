import { useEffect, useMemo, useRef, useState } from "react";
import { buildMatrix } from "@/lib/sxd/engine";
import { useBuildInputs } from "@/lib/sxd/inputs";
import { Delta } from "@/components/charts";
import { ClientFilePreview } from "@/components/client-file-preview";
import { CheckItem, Kpi, NumberInput, Panel } from "@/components/player-ui";
import { all, LATEST_BACKEND } from "@/lib/allplayers/data";
import builtInFinal from "@/data/master_final.json";
import { runAllPlayers, type MasterValues } from "@/lib/allplayers/engine";
import { buildMaster, downloadCalculation } from "@/lib/allplayers/output";
import { buildClientFile } from "@/lib/allplayers/clientFile";
import { buildClientFileExcel } from "@/lib/allplayers/clientFileExcel";
import { buildMonthWorkbooks, openOutputFolder, type BuildWorkbooksResult } from "@/lib/allplayers/buildWorkbooks";
import { workbookSpec } from "@/lib/allplayers/workbooks";
import { getClientFile, getInputMasterFile, useInputMaster } from "@/lib/allplayers/inputMaster";
import { getInputFile, useMonthlyRun } from "@/lib/allplayers/store";
import { useDelhivery, useDelhiveryResults } from "@/lib/delhivery/store";
import { parseDemandFile } from "@/lib/logistics/parse";
import { fmtMn, fmtPct, labelMonth, shiftMonth } from "@/lib/logistics/model";
import { useDesk } from "@/lib/logistics/store";
import { masterForWriting, useFinalMaster } from "@/lib/players/finalMaster";
import { saveBlob } from "@/lib/players/master";
import { useXbResults, useXpressbees } from "@/lib/xpressbees/store";

const REFERENCE = [
  {
    file: "Logistics Demand_FY26.xlsx",
    url: "/reference/Logistics Demand_FY26.xlsx",
    title: "Logistics Demand file",
    used: "Demand_Data — company formulas (Shipped GMV, orders, FWD = orders × O2S, REV), O2S / U2R per company; Shipment Number — Actual total.",
  },
  {
    file: "eLogistics Datamodel_Final.xlsx",
    url: "/reference/eLogistics Datamodel_Final.xlsx",
    title: "E-Logistics Data Model – Final",
    used: "Demand_Shipped U 141025 — named demand, captive shares (Ekart / ATS / Valmo), supply by player and the supply − demand check; Demand_vF and Supply_vF_New feed the master.",
  },
];

export function MonthlyRun() {
  const input = useMonthlyRun((s) => s.input);
  // Supply x Demand matrix for the run's month (needs the Delhivery raw file with account names + Xpressbees files)
  const sxdReady = useBuildInputs();
  const sxdMatrix = useMemo(() => (sxdReady.inputs ? buildMatrix(sxdReady.inputs) : null), [sxdReady.inputs]);
  const assumptions = useMonthlyRun((s) => s.assumptions);
  const monthOverride = useMonthlyRun((s) => s.monthOverride);
  const setMonthOverride = useMonthlyRun((s) => s.setMonthOverride);
  const setInput = useMonthlyRun((s) => s.setInput);
  const clearInput = useMonthlyRun((s) => s.clearInput);
  const setAssumption = useMonthlyRun((s) => s.setAssumption);
  const clearDeskRun = useDesk((s) => s.clearRun);
  const setDeskMonth = useDesk((s) => s.setMonth);
  const clearDelhiveryMonth = useDelhivery((s) => s.clearMonth);
  const clearXpressbeesMonth = useXpressbees((s) => s.clearMonth);
  const finalMaster = useFinalMaster((s) => s.info);
  const clearFinalMaster = useFinalMaster((s) => s.clear);
  const generatedMaster = useInputMaster((s) => s.generated);
  const inputMaster = useInputMaster((s) => s.input);
  const clientFile = useInputMaster((s) => s.client);
  const saveGeneratedMaster = useInputMaster((s) => s.saveGenerated);
  const saveClient = useInputMaster((s) => s.saveClient);
  const loadInputMaster = useInputMaster((s) => s.loadInput);
  const clearMasterWorkflow = useInputMaster((s) => s.clear);
  const clearInputMaster = useInputMaster((s) => s.clearInput);
  const dlAll = useDelhiveryResults();
  const xbAll = useXbResults();
  const fileRef = useRef<HTMLInputElement>(null);
  const inputMasterRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [msg, setMsg] = useState<{ ok: boolean; text: string } | null>(null);
  const [building, setBuilding] = useState(false);
  const [readingMaster, setReadingMaster] = useState(false);
  const [buildingClient, setBuildingClient] = useState(false);
  const [workflowError, setWorkflowError] = useState<string | null>(null);
  const [clientPreview, setClientPreview] = useState<ArrayBuffer | null>(null);
  const [allCompanies, setAllCompanies] = useState(false);
  const [metricTab, setMetricTab] = useState<string | null>(null);
  const [fullBuild, setFullBuild] = useState<{ busy: boolean; result: BuildWorkbooksResult | null }>({ busy: false, result: null });
  /** One-click run: waits for the recalculation (e.g. after confirming the calculated total), then builds every file. */
  const [autoBuild, setAutoBuild] = useState(false);
  /** Files of the last full build, each with its own download button (browsers block several automatic downloads). */
  const [madeFiles, setMadeFiles] = useState<{ name: string; blob: Blob }[]>([]);

  const detected = input?.detectedMonth ?? null;
  const inputMonth = monthOverride ?? detected;
  const monthChoices = useMemo(() => {
    if (!detected) return [] as string[];
    return Array.from({ length: 25 }, (_, i) => shiftMonth(detected, i - 12));
  }, [detected]);
  const target = inputMonth;
  const dl = target ? dlAll[target] : undefined;
  const xb = target ? xbAll[target] : undefined;
  const referenceActual = target ? all.actual[target] : undefined;
  const demandActual = input?.actualTotalShipments ?? referenceActual ?? assumptions.actualOverride ?? null;
  // The master November builds on: your uploaded final master, else the built-in one
  // (Oct'26 finalised for every tab + your finalised Nov'26 Delhivery and Xpressbees tabs).
  const baseSheets = (finalMaster?.sheets ?? (builtInFinal as { sheets: Record<string, { values: MasterValues[string] }> }).sheets) as Record<string, { values: MasterValues[string] }>;
  const baseName = finalMaster?.name ?? "built-in master (Oct'26 final + Nov'26 Delhivery / Xpressbees)";
  const overrides: MasterValues = useMemo(() => Object.fromEntries(Object.entries(baseSheets).map(([k, v]) => [k, v.values])), [baseSheets]);
  const finalDl = target ? (baseSheets.Delhivery?.values[22]?.[target] ?? null) : null;
  const finalXb = target ? (baseSheets.Xpressbees?.values[22]?.[target] ?? null) : null;

  const run = useMemo(() => {
    if (!input || !inputMonth || !target) return null;
    try {
      return runAllPlayers({
        inputMonth,
        players: input.players,
        actualTotalShipments: input.actualTotalShipments,
        demandPlayerShipments: input.demandPlayerShipments,
        delhivery: assumptions.delhiveryOverride ?? finalDl ?? (dl?.ok ? dl.result.total : null),
        xpressbees: assumptions.xpressbeesOverride ?? finalXb ?? (xb?.ok ? xb.result.total : null),
        delhiverySource: assumptions.delhiveryOverride != null ? "Typed in" : finalDl != null ? `Your finalised master (${labelMonth(target)} Delhivery tab)` : undefined,
        xpressbeesSource: assumptions.xpressbeesOverride != null ? "Typed in" : finalXb != null ? `Your finalised master (${labelMonth(target)} Xpressbees tab)` : undefined,
        festiveMonth: assumptions.festiveMonth ?? target,
        gapTarget: assumptions.gapTarget,
        actualOverride: assumptions.actualOverride,
        overrides,
      });
    } catch (e) {
      return e instanceof Error ? e : new Error(String(e));
    }
  }, [input, inputMonth, target, dl, xb, assumptions, overrides, finalDl, finalXb]);
  const r = run instanceof Error ? null : run;

  async function onFile(file: File) {
    setBusy(true);
    setError(null);
    try {
      const buf = await file.arrayBuffer();
      const parsed = parseDemandFile(buf, file.name);
      if (!parsed.detectedMonth) throw new Error("Could not read the month from the file’s “All players” sheet name.");
      await setInput(parsed, buf);
      // a new input file never reuses a total shipments figure confirmed for an earlier file
      setAssumption({ actualOverride: null });
      setDeskMonth(parsed.detectedMonth);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
    }
  }


  const playersFilled = input?.players.filter((p) => p.gmvCr != null).length ?? 0;
  // Finalised Delhivery / Xpressbees tabs already in the base master are kept as they are.
  const keepDl = finalDl != null && assumptions.delhiveryOverride == null;
  const keepXb = finalXb != null && assumptions.xpressbeesOverride == null;
  const canBuildMaster = Boolean(
    r &&
      (dl?.ok || keepDl) &&
      (xb?.ok || keepXb) &&
      r.gap >= 0.01 &&
      r.gap <= 0.5 &&
      demandActual != null,
  );
  const masterBlockReason = demandActual == null
    ? `The input has no Total Shipment row for ${labelMonth(target ?? "")}. Type the ${labelMonth(target ?? "")} demand total in “Demand total override”, or confirm the calculated total.`
    : !dl?.ok && !keepDl
      ? `The ${labelMonth(target ?? "")} Delhivery results are missing. Complete the Delhivery upload/generation first.`
      : !xb?.ok && !keepXb
        ? `The ${labelMonth(target ?? "")} Xpressbees results are missing. Complete the Xpressbees upload/generation first.`
        : r && (r.gap < 0.01 || r.gap > 0.5)
          ? `Supply − demand is ${r.gap.toFixed(2)} Mn; adjust it to the required 0.01–0.50 Mn range.`
          : null;

  useEffect(() => {
    if (!autoBuild || fullBuild.busy) return;
    if (canBuildMaster) {
      setAutoBuild(false);
      void buildEverything();
    } else if (masterBlockReason && demandActual != null) {
      setAutoBuild(false);
      setFullBuild({ busy: false, result: { ok: false, error: masterBlockReason } });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [autoBuild, canBuildMaster, demandActual, masterBlockReason, fullBuild.busy]);

  function makeEverything() {
    if (!r) return;
    setFullBuild({ busy: false, result: null });
    // No Total Shipment in the input: use the portal's calculated total (shown on the page; change it in step 3 if needed)
    if (demandActual == null) setAssumption({ actualOverride: Number(r.demandTotal.toFixed(3)) });
    setAutoBuild(true);
  }

  useEffect(() => {
    if (!clientFile) {
      setClientPreview(null);
      return;
    }
    void getClientFile()
      .then(setClientPreview)
      .catch((e) => setWorkflowError(e instanceof Error ? e.message : String(e)));
    return () => setClientPreview(null);
  }, [clientFile]);

  async function onInputMaster(file: File) {
    setReadingMaster(true);
    setWorkflowError(null);
    try {
      await loadInputMaster(file);
      // A reviewed master re-generates the Client File straight away.
      const out = await makeClient(await file.arrayBuffer(), file.name);
      const buf = await out.blob.arrayBuffer();
      await saveClient(out.fileName, buf);
      setClientPreview(buf);
      saveBlob(new Blob([buf]), out.fileName);
      setMsg({ ok: true, text: `Client File rebuilt from your reviewed master “${file.name}” and downloaded (${out.fileName}). ${out.note}` });
    } catch (e) {
      setWorkflowError(e instanceof Error ? e.message : String(e));
    } finally {
      setReadingMaster(false);
    }
  }

  async function buildCurrentMaster() {
    if (!r) throw new Error("Complete the calculation before generating the Master Sheet.");
    const base = await masterForWriting(finalMaster);
    const out = await buildMaster(r, base, overrides, dl?.ok ? dl.result : null, xb?.ok ? xb.result : null, { delhivery: keepDl, xpressbees: keepXb });
    await saveGeneratedMaster(out.fileName, await out.blob.arrayBuffer());
    return out;
  }

  const b64 = (buf: ArrayBuffer) => {
    const bytes = new Uint8Array(buf);
    let bin = "";
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  };
  const unb64 = (s: string) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));

  /**
   * Client File from a master: built with Excel on this laptop (keeps the template's charts and pictures,
   * adds a missing month to the template first). If Excel is unavailable, the in-browser builder is used.
   */
  async function makeClient(masterBuf: ArrayBuffer, masterName: string): Promise<{ blob: Blob; fileName: string; note: string }> {
    const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    try {
      const res = await buildClientFileExcel({ data: { masterName, masterB64: b64(masterBuf) } });
      if (res.ok && res.b64 && res.fileName) {
        const extra = (res.log ?? []).filter((l) => l.startsWith("Client template rolled"));
        return { blob: new Blob([unb64(res.b64)], { type: xlsx }), fileName: res.fileName, note: `Built with Excel; copy saved in ${res.folder}.${extra.length ? ` ${extra.join("; ")}.` : ""}` };
      }
      const out = await buildClientFile(masterBuf, masterName);
      return { ...out, note: `Excel step failed (${res.error ?? "unknown"}), so the in-browser builder was used; Excel may ask to repair this file.` };
    } catch (e) {
      const out = await buildClientFile(masterBuf, masterName);
      return { ...out, note: `Excel step unavailable (${e instanceof Error ? e.message : String(e)}), so the in-browser builder was used; Excel may ask to repair this file.` };
    }
  }

  /**
   * Full monthly build: Logistics Demand file + Data Model with the new month (Excel on this laptop),
   * master with its player totals linked to the Data Model, and the Client File from that master.
   */
  async function buildEverything() {
    if (!r || !input) return;
    setFullBuild({ busy: true, result: null });
    setMadeFiles([]);
    setMsg(null);
    try {
      const master = await buildCurrentMaster();
      const inputBuf = await getInputFile();
      if (!inputBuf) throw new Error("The input file is no longer stored in this browser. Upload it again in step 1.");
      const res = await buildMonthWorkbooks({
        data: {
          spec: { ...workbookSpec(r, input.players, input.sheet), sxd: sxdMatrix ? { demand: sxdMatrix.demand, amt: sxdMatrix.amt } : null },
          inputFileName: input.fileName,
          inputFileB64: b64(inputBuf),
          masterName: master.fileName,
          masterB64: b64(await master.blob.arrayBuffer()),
        },
      });
      if (!res.ok || !res.files) throw new Error(res.error ?? "The Excel step failed.");
      const xlsx = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
      const made = res.files.map((f) => ({ name: f.name, blob: new Blob([unb64(f.b64)], { type: xlsx }) }));
      const linkedMaster = res.files.find((f) => f.name === master.fileName);
      if (linkedMaster) {
        const buf = unb64(linkedMaster.b64).buffer as ArrayBuffer;
        await saveGeneratedMaster(master.fileName, buf);
        const out = await makeClient(buf, master.fileName);
        res.log = [...(res.log ?? []), `Client File: ${out.note}`];
        const file = await out.blob.arrayBuffer();
        await saveClient(out.fileName, file);
        setClientPreview(file);
        made.push({ name: out.fileName, blob: new Blob([file], { type: xlsx }) });
        res.files.push({ name: out.fileName, b64: "" });
      }
      for (const f of res.files) f.b64 = ""; // keep memory small; the blobs above hold the files
      setMadeFiles(made);
      setFullBuild({ busy: false, result: res });
    } catch (e) {
      setFullBuild({ busy: false, result: { ok: false, error: e instanceof Error ? e.message : String(e) } });
    }
  }

  /** Master Sheet and Client File in one go: both downloaded, the client built from that exact master. */
  async function downloadMasterAndClient() {
    setBuilding(true);
    setMsg(null);
    setWorkflowError(null);
    try {
      const master = await buildCurrentMaster();
      saveBlob(master.blob, master.fileName);
      const out = await makeClient(await master.blob.arrayBuffer(), master.fileName);
      const file = await out.blob.arrayBuffer();
      await saveClient(out.fileName, file);
      setClientPreview(file);
      saveBlob(new Blob([file]), out.fileName);
      setMsg({ ok: true, text: `Downloaded ${master.fileName} and ${out.fileName}. ${out.note} If you edit the master, upload it in step 5 and the Client File is rebuilt from your version.` });
    } catch (e) {
      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
    } finally {
      setBuilding(false);
    }
  }

  async function downloadClientFile() {
    setBuildingClient(true);
    setWorkflowError(null);
    try {
      let sourceFile: ArrayBuffer | null;
      let sourceName: string;
      if (inputMaster) {
        sourceFile = await getInputMasterFile();
        sourceName = inputMaster.name;
      } else {
        const master = await buildCurrentMaster();
        sourceFile = await master.blob.arrayBuffer();
        sourceName = master.fileName;
      }
      if (!sourceFile) throw new Error("The selected Master Sheet is no longer available. Generate or upload it again, then retry.");
      const out = await makeClient(sourceFile, sourceName);
      const file = await out.blob.arrayBuffer();
      await saveClient(out.fileName, file);
      setClientPreview(file);
      setMsg({ ok: true, text: `Client File generated from ${inputMaster ? "your reviewed Master Sheet" : `the ${labelMonth(target ?? "")} automation Master Sheet`}. It is now available in the portal preview below.` });
    } catch (e) {
      setWorkflowError(e instanceof Error ? e.message : String(e));
    } finally {
      setBuildingClient(false);
    }
  }

  return (
    <div className="mb-6 space-y-4">

      {/* 1 — Input file */}
      <Panel
        kicker="1  INPUT FILE"
        title={input ? `${input.fileName} · generates ${labelMonth(target ?? "")} numbers` : "Demand-player input file"}
        action={
          <div className="flex flex-wrap gap-2">
            <input ref={fileRef} type="file" accept=".xlsx,.xlsm,.xls" className="hidden" onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ""; if (f) void onFile(f); }} />
            <button type="button" disabled={busy} className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60" onClick={() => fileRef.current?.click()}>
              {busy ? "Reading…" : input ? "Replace input file" : "Upload input file"}
            </button>
            {input ? (
              <>
                <button type="button" className="rounded-md border border-line bg-surface px-3 py-2 text-sm" onClick={async () => { const b = await getInputFile(); if (b) saveBlob(new Blob([b]), input.fileName); }}>
                  Download input
                </button>
                <button type="button" className="rounded-md border border-line bg-raised px-3 py-2 text-sm" onClick={() => void clearInput()}>
                  Remove
                </button>
              </>
            ) : null}
          </div>
        }
      >
        {error ? <p className="mb-2 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{error}</p> : null}
        {input ? (
          <>
            <p className="mb-2 text-sm text-muted">
              Sheet “{input.sheet}” · {playersFilled} of {input.players.length} demand players with data · uploaded {new Date(input.uploadedAt).toLocaleString()}
            </p>
            {input.actualTotalShipments != null ? (
              <p className="mb-2 rounded-md bg-pine-soft px-3 py-2 text-sm text-pine">
                Direct {labelMonth(inputMonth ?? "")} Total Shipment from input: {fmtMn(input.actualTotalShipments, 3)} Mn
              </p>
            ) : referenceActual != null ? (
              <p className="mb-2 rounded-md bg-pine-soft px-3 py-2 text-sm text-pine">
                The input has no Total Shipment row. Using {labelMonth(inputMonth ?? "")} Shipment Number / Actual from the Logistics Demand reference workbook: {fmtMn(referenceActual, 3)} Mn.
              </p>
            ) : (
              <p className="mb-2 rounded-md bg-copper-soft px-3 py-2 text-sm">
                No Total Shipment / Actual total was found in this upload or the Logistics Demand reference workbook.
              </p>
            )}
            <div className="mb-3 flex flex-wrap items-center gap-2 rounded-md bg-surface px-3 py-2 text-sm">
              <label htmlFor="treat-as-month" className="font-medium">
                Treat this file’s data as
              </label>
              <select
                id="treat-as-month"
                className="rounded-md border border-line bg-raised px-2 py-1 text-sm"
                value={inputMonth ?? ""}
                onChange={(e) => {
                  const selected = e.target.value;
                  setMonthOverride(selected === detected ? null : selected);
                  setDeskMonth(selected);
                }}
              >
                {monthChoices.map((m) => (
                  <option key={m} value={m}>
                    {labelMonth(m)}
                  </option>
                ))}
              </select>
              <span className="text-xs text-muted">
                {monthOverride && monthOverride !== detected
                  ? `Overriding the sheet name (“${input.sheet}” reads as ${labelMonth(detected ?? "")}). Generates ${labelMonth(target ?? "")}.`
                  : `Read from the sheet name. Generates ${labelMonth(target ?? "")}.`}
              </span>
              {monthOverride && monthOverride !== detected ? (
                <button type="button" className="rounded-md border border-line bg-raised px-2 py-1 text-xs" onClick={() => setMonthOverride(null)}>
                  Reset
                </button>
              ) : null}
            </div>
            {input.warnings.length ? (
              <ul className="mb-2 space-y-0.5 text-xs text-muted">
                {input.warnings.map((w) => (
                  <li key={w}>• {w}</li>
                ))}
              </ul>
            ) : null}
            <div className="max-h-72 overflow-auto rounded-md border border-line">
              <table className="w-full min-w-[640px] text-left text-sm">
                <thead className="sticky top-0 bg-surface text-xs text-muted">
                  <tr>
                    {["Player", "Gross GMV (₹ Cr)", "AOV (₹)", "ASP (₹)", "Cancel", "RVP", "RTO"].map((h) => (
                      <th key={h} className="px-2 py-1.5 font-medium">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {input.players.map((p) => (
                    <tr key={p.name} className="border-t border-line">
                      <td className="px-2 py-1">{p.name}</td>
                      <td className="px-2 py-1 tabular-nums">{p.gmvCr == null ? "—" : p.gmvCr.toLocaleString("en-IN", { maximumFractionDigits: 1 })}</td>
                      <td className="px-2 py-1 tabular-nums">{p.aovInr == null ? "—" : Math.round(p.aovInr).toLocaleString("en-IN")}</td>
                      <td className="px-2 py-1 tabular-nums">{p.aspInr == null ? "—" : Math.round(p.aspInr).toLocaleString("en-IN")}</td>
                      <td className="px-2 py-1 tabular-nums">{fmtPct(p.cancel, 1)}</td>
                      <td className="px-2 py-1 tabular-nums">{fmtPct(p.rvp, 1)}</td>
                      <td className="px-2 py-1 tabular-nums">{fmtPct(p.rto ?? null, 1)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        ) : (
          <p className="text-sm text-muted">
            Upload the monthly “Elogistics data format” file (for example Sep'26). Its “All players” sheet, plus the Flipkart and Amazon tabs, are read;
            the original file is kept here for download.
          </p>
        )}
      </Panel>

      {/* 1b — One click: everything from the single input file */}
      {input && r ? (
        <Panel kicker="1b  ONE CLICK" title={`Make every ${labelMonth(r.target)} file from this input`}>
          <div id="one-click" className="scroll-mt-4" />
          <ul className="mb-3 grid gap-1 text-sm md:grid-cols-2">
            <li>✓ Input: {playersFilled} players (GMV, AOV, ASP, cancellations, RVP{input.players.some((p) => p.rto != null) ? ", RTO" : ""})</li>
            <li>{keepDl || dl?.ok ? "✓" : "✗"} Delhivery {labelMonth(r.target)}: {keepDl ? "your finalised master" : dl?.ok ? "from the raw file" : "missing — upload the raw file on Player-wise › Delhivery"}</li>
            <li>{keepXb || xb?.ok ? "✓" : "✗"} Xpressbees {labelMonth(r.target)}: {keepXb ? "your finalised master" : xb?.ok ? "from the raw file" : "missing — upload the raw file on Player-wise › Xpressbees"}</li>
            <li>
              {demandActual != null ? "✓" : "•"} Total shipments:{" "}
              {input.actualTotalShipments != null
                ? `${fmtMn(input.actualTotalShipments, 2)} Mn from the input`
                : assumptions.actualOverride != null
                  ? `${fmtMn(assumptions.actualOverride, 2)} Mn (confirmed / typed)`
                  : referenceActual != null
                    ? `${fmtMn(referenceActual, 2)} Mn from the reference workbook`
                    : `not in the input — the calculated ${fmtMn(r.demandTotal, 2)} Mn will be used`}
            </li>
            <li className="md:col-span-2">
              {sxdMatrix ? "✓" : "•"} Supply × Demand {labelMonth(r.target)}:{" "}
              {sxdMatrix
                ? "matrix ready — added to the Data Model (SupplyXDemand_v2 tab with every month, and a SupplyXDemand_VF table)"
                : `not ready — ${sxdReady.missing.join(" ") || "needs the Delhivery and Xpressbees raw files"} The other files are still made.`}
            </li>
          </ul>
          <button
            type="button"
            disabled={fullBuild.busy || autoBuild || (!(keepDl || dl?.ok)) || (!(keepXb || xb?.ok))}
            onClick={makeEverything}
            className="rounded-md bg-ink px-4 py-2.5 text-sm font-semibold text-surface disabled:opacity-50"
          >
            {fullBuild.busy || autoBuild
              ? "Making all files in Excel… (about 2–5 min)"
              : `Make all ${labelMonth(r.target)} files — Demand file, Data Model, Master, Client File`}
          </button>
          <p className="mt-2 text-xs text-muted">
            Everything is built on this laptop and downloaded; copies go to 03_Outputs › Monthly Run › {labelMonth(r.target)}. If you edit the master, upload it in step 5 and the Client File is rebuilt.
          </p>
          {fullBuild.result ? (
            fullBuild.result.ok ? (
              <div className="mt-3 rounded-md bg-pine-soft px-3 py-3 text-sm">
                <p className="font-medium text-pine">Done — all {madeFiles.length} files are saved in {fullBuild.result.folder}. Download each one here:</p>
                <div className="mt-2 flex flex-wrap gap-2">
                  {madeFiles.map((f) => (
                    <button key={f.name} type="button" className="rounded-md border border-pine bg-raised px-3 py-1.5 text-xs font-medium text-pine" onClick={() => saveBlob(f.blob, f.name)}>
                      ⬇ {f.name}
                    </button>
                  ))}
                  <button type="button" className="rounded-md bg-pine px-3 py-1.5 text-xs font-medium text-on-copper" onClick={() => void openOutputFolder({ data: { folder: fullBuild.result?.folder ?? "" } })}>
                    Open folder
                  </button>
                </div>
              </div>
            ) : (
              <p className="mt-3 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">Stopped: {fullBuild.result.error}</p>
            )
          ) : null}
          <div className="mt-4 grid gap-4 md:grid-cols-2">
            <div className="overflow-auto rounded-md border border-line">
              <table className="w-full text-sm">
                <thead className="bg-surface text-xs text-muted">
                  <tr>
                    <th className="px-2 py-1.5 text-left font-medium">Demand (Mn shipments)</th>
                    <th className="px-2 py-1.5 text-center font-medium">{labelMonth(r.prevMonth)}</th>
                    <th className="px-2 py-1.5 text-center font-medium">{labelMonth(r.target)}</th>
                    <th className="px-2 py-1.5 text-center font-medium">MoM</th>
                  </tr>
                </thead>
                <tbody>
                  {[...r.named.map((n) => [n.name, n.prev, n.value] as const), ["Others", r.othersPrev, r.others] as const, ["Total", r.demandTotalPrev, r.demandTotal] as const].map(([n, a, b]) => (
                    <tr key={n} className={`border-t border-line ${n === "Total" ? "font-semibold" : ""}`}>
                      <td className="px-2 py-1">{n}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{a == null ? "—" : fmtMn(a, 2)}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{fmtMn(b, 2)}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{a ? <Delta value={b / a - 1} /> : "—"}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="overflow-auto rounded-md border border-line">
              <table className="w-full text-sm">
                <thead className="bg-surface text-xs text-muted">
                  <tr>
                    <th className="px-2 py-1.5 text-left font-medium">Supply (Mn shipments)</th>
                    <th className="px-2 py-1.5 text-center font-medium">{labelMonth(r.prevMonth)}</th>
                    <th className="px-2 py-1.5 text-center font-medium">{labelMonth(r.target)}</th>
                    <th className="px-2 py-1.5 text-center font-medium">MoM</th>
                  </tr>
                </thead>
                <tbody>
                  {[...r.supply.map((x) => [x.name, x.prev, x.value] as const), ["Total", r.supply.reduce((t, x) => t + (x.prev ?? 0), 0) || null, r.supplyTotal] as const].map(([n, a, b]) => (
                    <tr key={n} className={`border-t border-line ${n === "Total" ? "font-semibold" : ""}`}>
                      <td className="px-2 py-1">{n}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{a == null ? "—" : fmtMn(a, 2)}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{fmtMn(b, 2)}</td>
                      <td className="px-2 py-1 text-center tabular-nums">{a ? <Delta value={b / a - 1} /> : "—"}</td>
                    </tr>
                  ))}
                  <tr className="border-t border-line text-muted">
                    <td className="px-2 py-1">Supply − demand</td>
                    <td />
                    <td className="px-2 py-1 text-center tabular-nums">{fmtMn(r.gap, 2)}</td>
                    <td />
                  </tr>
                </tbody>
              </table>
            </div>
          </div>
        </Panel>
      ) : null}

      {/* 2 — Internal calculation sheets */}
      <Panel kicker="2  INTERNAL CALCULATION SHEETS" title="Back-end files used for the calculation">
        <div className="grid gap-3 md:grid-cols-2">
          {REFERENCE.map((f) => (
            <div key={f.file} className="rounded-md bg-surface p-3 text-sm">
              <div className="flex items-start justify-between gap-2">
                <div>
                  <p className="font-semibold">{f.title}</p>
                  <p className="text-xs text-muted">{f.file}</p>
                </div>
                <a href={f.url} download={f.file} className="shrink-0 rounded-md border border-line bg-raised px-2.5 py-1.5 text-xs">
                  Download
                </a>
              </div>
              <p className="mt-2 text-xs text-muted">{f.used}</p>
            </div>
          ))}
        </div>
        <div className="mt-3 overflow-x-auto">
          {inputMonth ? (
            <p className="mb-2 text-xs text-muted">
              Target internal month: <b>{labelMonth(inputMonth)}</b>
            </p>
          ) : null}
          <table className="w-full min-w-[620px] text-left text-sm">
            <thead className="text-xs text-muted">
              <tr>
                <th className="py-1.5 font-medium">From the files</th>
                {[shiftMonth(inputMonth ?? LATEST_BACKEND, -2), shiftMonth(inputMonth ?? LATEST_BACKEND, -1), inputMonth ?? LATEST_BACKEND].map((m) => (
                  <th key={m} className="py-1.5 text-right font-medium">{labelMonth(m)}</th>
                ))}
              </tr>
            </thead>
            <tbody>
              {(
                [
                  ["Demand total (Actual)", all.actual],
                  ["Meesho demand", all.dm.namedDemand.Meesho],
                  ["Flipkart demand", all.dm.namedDemand.Flipkart],
                  ["Amazon demand", all.dm.namedDemand.Amazon],
                  ["Supply total", all.dm.supplyTotal],
                  ["Ekart share of Flipkart + Myntra", all.dm.captiveShare.Ekart],
                  ["ATS share of Amazon", all.dm.captiveShare.ATS],
                  ["Valmo share of Meesho", all.dm.captiveShare.Valmo],
                ] as const
              ).map(([label, series]) => (
                <tr key={label} className="border-t border-line">
                  <td className="py-1.5">{label}</td>
                  {[shiftMonth(inputMonth ?? LATEST_BACKEND, -2), shiftMonth(inputMonth ?? LATEST_BACKEND, -1), inputMonth ?? LATEST_BACKEND].map((m) => {
                    const v = series[m];
                    return (
                      <td key={m} className="py-1.5 text-right tabular-nums">
                        {v == null ? "—" : v < 1.5 ? fmtPct(v, 2) : fmtMn(v, 2)}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </Panel>

      {run instanceof Error ? <p className="rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{run.message}</p> : null}

      {r ? (
        <>
          {/* 3 — Calculation */}
          <Panel kicker="3  CALCULATION" title={`How ${labelMonth(r.target)} was built`}>
            <div className="mb-3 grid grid-cols-2 gap-3 lg:grid-cols-4">
              <Kpi label={`Demand ${labelMonth(r.target)}`} value={`${fmtMn(r.demandTotal, 2)} Mn`} sub={<>vs {labelMonth(r.prevMonth)} <Delta value={r.demandTotalPrev ? r.demandTotal / r.demandTotalPrev - 1 : null} /></>} strong />
              <Kpi label="Supply" value={`${fmtMn(r.supplyTotal, 2)} Mn`} sub="captive + 3PL" />
              <Kpi label="Supply − Demand" value={`${r.gap >= 0 ? "+" : ""}${r.gap.toFixed(2)} Mn`} sub={r.gap >= 0 ? "not negative ✓" : "below demand ✗"} />
              <Kpi label="Festive alignment" value={`${labelMonth(r.target)} ↔ ${labelMonth(r.festive.analogue)}`} sub={`industry ratio ×${r.festive.industryRatio.toFixed(3)}`} />
            </div>
            <div className="mb-3 flex flex-wrap items-center gap-4 rounded-md bg-surface px-3 py-2 text-sm">
              <label className="flex items-center gap-2">
                <span className="text-muted">This year’s festive peak</span>
                <select
                  value={assumptions.festiveMonth ?? `${r.target.slice(0, 4)}-10`}
                  onChange={(e) => setAssumption({ festiveMonth: e.target.value })}
                  className="rounded-md border border-line bg-raised px-2 py-1"
                >
                  {["08", "09", "10", "11"].map((m) => (
                    <option key={m} value={`${r.target.slice(0, 4)}-${m}`}>{labelMonth(`${r.target.slice(0, 4)}-${m}`)}</option>
                  ))}
                </select>
              </label>
              <label className="flex items-center gap-2">
                <span className="text-muted">Supply − demand target (Mn)</span>
                <NumberInput value={assumptions.gapTarget} step={0.05} onCommit={(n) => setAssumption({ gapTarget: n ?? 0.1 })} />
              </label>
              <label className="flex items-center gap-2">
                <span className="text-muted">Delhivery total (Mn)</span>
                <NumberInput
                  value={Number((assumptions.delhiveryOverride ?? finalDl ?? (dl?.ok ? dl.result.total : 0)).toFixed(3))}
                  step={1}
                  onCommit={(n) => setAssumption({ delhiveryOverride: n })}
                  wide
                />
                {assumptions.delhiveryOverride != null ? (
                  <button type="button" className="text-xs text-copper underline" onClick={() => setAssumption({ delhiveryOverride: null })}>
                    {finalDl != null ? "use master" : "use page"}
                  </button>
                ) : null}
              </label>
              <label className="flex items-center gap-2">
                <span className="text-muted">Xpressbees total (Mn)</span>
                <NumberInput
                  value={Number((assumptions.xpressbeesOverride ?? finalXb ?? (xb?.ok ? xb.result.total : 0)).toFixed(3))}
                  step={1}
                  onCommit={(n) => setAssumption({ xpressbeesOverride: n })}
                  wide
                />
                {assumptions.xpressbeesOverride != null ? (
                  <button type="button" className="text-xs text-copper underline" onClick={() => setAssumption({ xpressbeesOverride: null })}>
                    {finalXb != null ? "use master" : "use page"}
                  </button>
                ) : null}
              </label>
              <label className="flex items-center gap-2">
                <span className="text-muted">Demand total override (Mn)</span>
                <NumberInput value={Number((assumptions.actualOverride ?? r.demandTotal).toFixed(2))} step={1} onCommit={(n) => setAssumption({ actualOverride: n })} wide />
                {assumptions.actualOverride != null ? (
                  <button type="button" className="text-xs text-copper underline" onClick={() => setAssumption({ actualOverride: null })}>
                    use calculated
                  </button>
                ) : null}
              </label>
            </div>

            <h4 className="mb-1 font-semibold">a. Demand by company (Logistics Demand file formulas)</h4>
            <p className="mb-2 text-xs text-muted">
              {labelMonth(r.target)} total = FWD (Shipped GMV × 10 ÷ AOV × O2S) + REV (Shipped GMV × RVP × 10 ÷ (ASP × U2R)).
              The uploaded {labelMonth(r.target)} file is calculated directly; no projection to the next month is applied.
              Bottom-up {fmtMn(r.bottomUpInput, 2)} Mn.
            </p>
            <div className="max-h-80 overflow-auto rounded-md border border-line">
              <table className="w-full min-w-[720px] text-left text-sm">
                <thead className="sticky top-0 bg-surface text-xs text-muted">
                  <tr>
                    {["Company", "Method", `${labelMonth(r.inputMonth)} (Mn)`, labelMonth(r.festive.analoguePrev), labelMonth(r.festive.analogue), "Festive ratio", `${labelMonth(r.target)} (Mn)`].map((h, i) => (
                      <th key={`${i}-${h}`} className="px-2 py-1.5 font-medium">{h}</th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  {[...r.companies].sort((a, b) => b.forecast - a.forecast).slice(0, allCompanies ? 200 : 12).map((c) => (
                    <tr key={c.name} className="border-t border-line">
                      <td className="px-2 py-1">{c.name}</td>
                      <td className="px-2 py-1 text-xs text-muted">{c.method}</td>
                      <td className="px-2 py-1 tabular-nums">{fmtMn(c.inputTotal, 2)}</td>
                      <td className="px-2 py-1 tabular-nums text-muted">{fmtMn(c.analoguePrev, 2)}</td>
                      <td className="px-2 py-1 tabular-nums text-muted">{fmtMn(c.analogue, 2)}</td>
                      <td className="px-2 py-1 tabular-nums">×{c.ratio.toFixed(3)}{c.ratioSource === "industry" ? " (industry)" : ""}</td>
                      <td className="px-2 py-1 font-medium tabular-nums">{fmtMn(c.forecast, 2)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <button type="button" className="mt-1 text-sm text-copper underline underline-offset-2" onClick={() => setAllCompanies(!allCompanies)}>
              {allCompanies ? "Show top 12" : `Show all ${r.companies.length} companies`}
            </button>

            <div className="mt-4 grid gap-4 lg:grid-cols-2">
              <div>
                <h4 className="mb-1 font-semibold">b. Demand total and players (Data Model)</h4>
                <p className="mb-2 text-xs text-muted">
                  Total = bottom-up × {r.actualRatio.toFixed(4)} (average Actual ÷ bottom-up, {r.actualRatioMonths.map((m) => labelMonth(m.month)).join(", ")}). Each player = its bottom-up × its own
                  calibration to the master; Others = total − named.
                </p>
                <table className="w-full text-left text-sm">
                  <thead className="text-xs text-muted">
                    <tr><th className="py-1 font-medium">Player</th><th className="py-1 pl-3 text-right font-medium">Calibration</th><th className="py-1 pl-3 text-right font-medium">{labelMonth(r.prevMonth)}</th><th className="py-1 pl-3 text-right font-medium">{labelMonth(r.target)}</th><th className="py-1 pl-3 text-right font-medium">MoM</th></tr>
                  </thead>
                  <tbody>
                    {[...r.named.map((n) => ({ name: n.name, cal: n.calibration as number | null, prev: n.prev, value: n.value })), { name: "Others", cal: null, prev: r.othersPrev, value: r.others }].map((n) => (
                      <tr key={n.name} className="border-t border-line">
                        <td className="py-1">{n.name}</td>
                        <td className="py-1 text-right font-mono text-xs">{n.cal == null ? "residual" : `×${n.cal.toFixed(3)}`}</td>
                        <td className="py-1 pl-3 text-right tabular-nums">{fmtMn(n.prev, 2)}</td>
                        <td className="py-1 pl-3 text-right font-medium tabular-nums">{fmtMn(n.value, 2)}</td>
                        <td className="py-1 text-right"><Delta value={n.prev ? n.value / n.prev - 1 : null} /></td>
                      </tr>
                    ))}
                    <tr className="border-t border-ink font-semibold"><td className="py-1">Demand total</td><td /><td className="py-1 pl-3 text-right tabular-nums">{fmtMn(r.demandTotalPrev, 2)}</td><td className="py-1 pl-3 text-right tabular-nums">{fmtMn(r.demandTotal, 2)}</td><td className="py-1 text-right"><Delta value={r.demandTotalPrev ? r.demandTotal / r.demandTotalPrev - 1 : null} /></td></tr>
                  </tbody>
                </table>
              </div>
              <div>
                <h4 className="mb-1 font-semibold">c. Supply by player (Data Model) and the constraint</h4>
                <table className="w-full text-left text-sm">
                  <thead className="text-xs text-muted">
                    <tr><th className="py-1 font-medium">Player</th><th className="py-1 pl-3 text-right font-medium">{labelMonth(r.prevMonth)}</th><th className="py-1 pl-3 text-right font-medium">{labelMonth(r.target)}</th><th className="py-1 pl-3 text-right font-medium">MoM</th></tr>
                  </thead>
                  <tbody>
                    {r.supply.map((s) => (
                      <tr key={s.name} className="border-t border-line" title={s.method}>
                        <td className="py-1">{s.name}<span className="block text-[11px] text-muted">{s.method}</span></td>
                        <td className="py-1 pl-3 text-right tabular-nums">{fmtMn(s.prev, 2)}</td>
                        <td className="py-1 pl-3 text-right font-medium tabular-nums">{fmtMn(s.value, 2)}</td>
                        <td className="py-1 text-right"><Delta value={s.prev ? s.value / s.prev - 1 : null} /></td>
                      </tr>
                    ))}
                    <tr className="border-t border-ink font-semibold"><td className="py-1">Supply (in constraint)</td><td /><td className="py-1 pl-3 text-right tabular-nums">{fmtMn(r.supplyTotal, 2)}</td><td /></tr>
                    <tr className="font-semibold"><td className="py-1">Supply − Demand</td><td /><td className={`py-1 text-right tabular-nums ${r.gap >= 0 ? "text-pine" : "text-brick"}`}>{r.gap >= 0 ? "+" : ""}{r.gap.toFixed(2)}</td><td /></tr>
                  </tbody>
                </table>
              </div>
            </div>
            <ul className="mt-3 grid gap-2 md:grid-cols-2">
              {r.checks.map((c) => <CheckItem key={c.title} check={c} />)}
            </ul>
          </Panel>

          {/* 4 — Output */}
          <Panel kicker="3b  PLAYER ROWS" title={`Every other row of each tab — ${labelMonth(r.prevMonth)} → ${labelMonth(r.target)}`}>
            <p className="mb-2 text-sm text-muted">
              Besides total shipments, each tab’s RTO, RVP, weight buckets, category / channel mix, Air, COD, revenue per shipment, yields and captive % move by the rules below. Rows not listed are carried or are the master’s own formulas.
            </p>
            <div className="mb-2 flex flex-wrap gap-1.5">
              {Object.keys(r.tabMetrics).filter((t) => Object.keys(r.tabMetrics[t]).length).map((t) => (
                <button key={t} type="button" onClick={() => setMetricTab(t)} className={`rounded-md border px-2.5 py-1 text-xs ${metricTab === t ? "border-ink bg-ink text-on-copper" : "border-line bg-surface"}`}>
                  {t}
                </button>
              ))}
            </div>
            {(() => {
              const t = metricTab && r.tabMetrics[metricTab] ? metricTab : Object.keys(r.tabMetrics).find((k) => Object.keys(r.tabMetrics[k]).length);
              const rows = t ? Object.values(r.tabMetrics[t]) : [];
              const f = (v: number | null) => (v == null ? "—" : Math.abs(v) <= 1.5 ? `${(v * 100).toFixed(2)}%` : v.toLocaleString("en-IN", { maximumFractionDigits: 3 }));
              return (
                <div className="overflow-x-auto">
                  <table className="w-full min-w-[720px] text-left text-sm">
                    <thead className="text-xs text-muted">
                      <tr><th className="py-1.5 font-medium">Row</th><th className="py-1.5 font-medium">Metric</th><th className="py-1.5 text-right font-medium">{labelMonth(r.prevMonth)}</th><th className="py-1.5 text-right font-medium">{labelMonth(r.target)}</th><th className="py-1.5 pl-4 font-medium">How</th></tr>
                    </thead>
                    <tbody>
                      {rows.map((m) => (
                        <tr key={m.row} className="border-t border-line">
                          <td className="py-1.5 tabular-nums text-muted">{m.row}</td>
                          <td className="py-1.5">{m.name}</td>
                          <td className="py-1.5 text-right tabular-nums">{f(m.prev)}</td>
                          <td className="py-1.5 text-right font-medium tabular-nums">{f(m.value)}</td>
                          <td className="py-1.5 pl-4 text-xs text-muted">{m.method}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              );
            })()}
          </Panel>
          <Panel
            kicker="4  OUTPUT FILE"
            title={`Logistics Master Sheet — ${labelMonth(r.target)}`}
            action={
              <div className="flex flex-wrap gap-2">
                <button
                  type="button"
                  disabled={building || !canBuildMaster}
                  aria-describedby={masterBlockReason ? "master-download-blocker" : undefined}
                  className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
                  onClick={async () => {
                    setBuilding(true);
                    setMsg(null);
                    try {
                      const out = await buildCurrentMaster();
                      saveBlob(out.blob, out.fileName);
                      setMsg({ ok: true, text: `${labelMonth(r.target)} written into ${out.log.length} tabs: ${out.log.map((l) => `${l.sheet} (${l.column})`).join(", ")}.` });
                    } catch (e) {
                      setMsg({ ok: false, text: e instanceof Error ? e.message : String(e) });
                    } finally {
                      setBuilding(false);
                    }
                  }}
                >
                  {building ? "Building master…" : `Download Master Sheet ${labelMonth(r.target)}`}
                </button>
                <button
                  type="button"
                  disabled={fullBuild.busy || building || !canBuildMaster}
                  className="rounded-md bg-ink px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
                  onClick={() => void buildEverything()}
                  title="Adds the month to the Logistics Demand file and the Data Model with Excel, links the master to the Data Model, and builds the Client File"
                >
                  {fullBuild.busy ? "Building all files in Excel… (about 1–2 min)" : `Build all ${labelMonth(r.target)} files (Demand file + Data Model + Master + Client)`}
                </button>
                <button
                  type="button"
                  disabled={building || !canBuildMaster}
                  className="rounded-md bg-pine px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
                  onClick={() => void downloadMasterAndClient()}
                >
                  {building ? "Building…" : `Download Master + Client File ${labelMonth(r.target)}`}
                </button>
                <button
                  type="button"
                  disabled={!canBuildMaster || buildingClient}
                  className="rounded-md border border-line bg-surface px-3 py-2 text-sm disabled:opacity-60"
                  onClick={() => void downloadClientFile()}
                >
                  {buildingClient ? "Building Client File…" : clientFile ? "Refresh Client File" : "Generate Client File"}
                </button>
                {clientFile ? (
                  <button
                    type="button"
                    className="rounded-md border border-line bg-raised px-3 py-2 text-sm"
                    onClick={async () => {
                      setWorkflowError(null);
                      try {
                        const file = await getClientFile();
                        if (!file) throw new Error("The generated Client File is no longer available. Generate it again.");
                        saveBlob(new Blob([file]), clientFile.name);
                      } catch (e) {
                        setWorkflowError(e instanceof Error ? e.message : String(e));
                      }
                    }}
                  >
                    Download Client File
                  </button>
                ) : null}
                <button type="button" className="rounded-md border border-line bg-surface px-3 py-2 text-sm" onClick={() => void downloadCalculation(r, input?.fileName ?? "", dl?.ok ? dl.result : null, xb?.ok ? xb.result : null)}>
                  Download calculation sheet
                </button>
              </div>
            }
          >
            <p className="mb-2 text-sm text-muted">
              One file, every player: base = {baseName}.{" "}
              {keepDl && keepXb
                ? `Delhivery and Xpressbees ${labelMonth(r.target)} are kept exactly as in your finalised master`
                : (dl?.ok || keepDl) && (xb?.ok || keepXb)
                  ? `${[keepDl ? "Delhivery" : null, keepXb ? "Xpressbees" : null].filter(Boolean).join(" and ") || "Neither"} kept from your finalised master; ${[!keepDl ? "Delhivery" : null, !keepXb ? "Xpressbees" : null].filter(Boolean).join(" and ")} from ${!keepDl && !keepXb ? "their pages" : "its page"}`
                  : `${[!dl?.ok && !keepDl ? "Delhivery" : null, !xb?.ok && !keepXb ? "Xpressbees" : null].filter(Boolean).join(" and ")} ${labelMonth(r.target)} upload/generation required`}
              ; the other tabs get {labelMonth(r.target)} from this calculation with the master’s own formulas.
            </p>
            {!canBuildMaster && masterBlockReason ? (
              <p id="master-download-blocker" role="status" className="mb-2 rounded-md bg-copper-soft px-3 py-2 text-sm text-ink">
                Master Sheet download is unavailable: {masterBlockReason}
                {demandActual == null ? (
                  <button type="button" className="ml-2 rounded-md border border-line bg-raised px-2 py-1 text-xs font-medium" onClick={() => setAssumption({ actualOverride: Number(r.demandTotal.toFixed(3)) })}>
                    Use calculated total {fmtMn(r.demandTotal, 2)} Mn
                  </button>
                ) : null}
              </p>
            ) : null}
            {msg ? <p className={`mb-2 rounded-md px-3 py-2 text-sm ${msg.ok ? "bg-pine-soft text-pine" : "bg-brick-soft text-brick"}`}>{msg.text}</p> : null}
            {fullBuild.result ? (
              fullBuild.result.ok ? (
                <div className="mb-3 rounded-md bg-pine-soft px-3 py-2 text-sm text-ink">
                  <p className="font-medium text-pine">
                    Made {fullBuild.result.files?.map((f) => f.name).join(" · ")}. Saved in {fullBuild.result.folder} — download them from the buttons in box 1b.
                  </p>
                  {fullBuild.result.checks ? (
                    <ul className="mt-1 grid gap-x-6 text-xs sm:grid-cols-2">
                      {[
                        ["Demand file bottom-up (Shipment Number › Demand – Other teams)", fullBuild.result.checks.shipmentNumberOtherTeams],
                        ["Shipment Number › Actual", fullBuild.result.checks.shipmentNumberActual],
                        ["Data Model demand total (Demand_vF)", fullBuild.result.checks.demandVfTotal],
                        ["Data Model Others (total − named players)", fullBuild.result.checks.dmOthers],
                        ["Data Model supply total (Supply_vF_New)", fullBuild.result.checks.supplyVfTotal],
                        ["Data Model supply − demand", fullBuild.result.checks.dmDeviation],
                      ].map(([k, v]) => (
                        <li key={String(k)} className="flex justify-between gap-3 border-b border-line py-1">
                          <span className="text-muted">{String(k)}</span>
                          <span className="tabular-nums">{typeof v === "number" ? v.toFixed(3) : String(v ?? "—")}</span>
                        </li>
                      ))}
                    </ul>
                  ) : null}
                  <details className="mt-1 text-xs">
                    <summary className="cursor-pointer text-muted">What was written where</summary>
                    <ul className="mt-1 space-y-0.5">{fullBuild.result.log?.map((l) => <li key={l}>• {l}</li>)}</ul>
                  </details>
                </div>
              ) : (
                <p className="mb-2 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">Full build failed: {fullBuild.result.error}</p>
              )
            ) : null}
            <div className="overflow-x-auto">
              <table className="w-full min-w-[560px] text-left text-sm">
                <thead className="text-xs text-muted">
                  <tr><th className="py-1.5 font-medium">Master tab</th><th className="py-1.5 font-medium">Side</th><th className="py-1.5 text-right font-medium">{labelMonth(r.prevMonth)}</th><th className="py-1.5 text-right font-medium">{labelMonth(r.target)}</th><th className="py-1.5 text-right font-medium">MoM</th></tr>
                </thead>
                <tbody>
                  {[
                    ...r.named.map((n) => ({ tab: n.name, side: "Demand", prev: n.prev, value: n.value })),
                    { tab: "Others", side: "Demand", prev: r.othersPrev, value: r.others },
                    ...r.supply.filter((s) => s.tab).map((s) => ({ tab: s.tab as string, side: "Supply", prev: s.prev, value: s.value })),
                  ].map((x) => (
                    <tr key={x.tab} className="border-t border-line">
                      <td className="py-1.5">{x.tab}</td>
                      <td className="py-1.5 text-muted">{x.side}</td>
                      <td className="py-1.5 text-right tabular-nums">{fmtMn(x.prev, 2)}</td>
                      <td className="py-1.5 text-right font-medium tabular-nums">{fmtMn(x.value, 2)}</td>
                      <td className="py-1.5 text-right"><Delta value={x.prev ? x.value / x.prev - 1 : null} /></td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </Panel>
          <Panel
            kicker="5  INPUT MASTER SHEET → CLIENT FILE"
            title="Upload your reviewed Master Sheet"
            action={
              <div className="flex flex-wrap gap-2">
                <input
                  ref={inputMasterRef}
                  type="file"
                  accept=".xlsx"
                  className="hidden"
                  onChange={(e) => {
                    const file = e.target.files?.[0];
                    e.target.value = "";
                    if (file) void onInputMaster(file);
                  }}
                />
                <button
                  type="button"
                  disabled={!generatedMaster || readingMaster}
                  className="rounded-md bg-copper px-3 py-2 text-sm font-medium text-on-copper disabled:opacity-60"
                  onClick={() => inputMasterRef.current?.click()}
                >
                  {readingMaster ? "Rebuilding Client File…" : inputMaster ? "Upload edited master again → new Client File" : "Upload edited master → new Client File"}
                </button>
                {inputMaster ? (
                  <button
                    type="button"
                    className="rounded-md border border-line bg-raised px-3 py-2 text-sm"
                    onClick={async () => {
                      setWorkflowError(null);
                      try {
                        await clearInputMaster();
                      } catch (e) {
                        setWorkflowError(e instanceof Error ? e.message : String(e));
                      }
                    }}
                  >
                    Remove upload
                  </button>
                ) : null}
              </div>
            }
          >
            <p className="text-sm text-muted">
              Edited the master after downloading it? Upload your edited copy here: the portal lists what you changed, rebuilds the Client File from your version and downloads it. Repeat as often as you like.
            </p>
            {workflowError ? <p className="mt-3 rounded-md bg-brick-soft px-3 py-2 text-sm text-brick">{workflowError}</p> : null}
            {generatedMaster ? (
              <p className="mt-2 text-sm">
                <span className="text-muted">Automation baseline: </span>
                <span className="break-all font-medium">{generatedMaster.name}</span>
                {inputMaster ? (
                  <span className="text-muted"> · compared with {inputMaster.name}</span>
                ) : (
                  <span className="text-muted"> · used for the Client File unless you upload a reviewed copy</span>
                )}
              </p>
            ) : (
              <p className="mt-2 rounded-md bg-copper-soft px-3 py-2 text-sm">
                Download the generated Master Sheet above first; it becomes the baseline for identifying your manual changes.
              </p>
            )}
            {generatedMaster ? (
              <>
                {inputMaster ? (
                  <>
                    <p className={`mt-2 rounded-md px-3 py-2 text-sm ${inputMaster.changeCount ? "bg-copper-soft" : "bg-pine-soft text-pine"}`}>
                      {inputMaster.changeCount
                        ? `${inputMaster.changeCount.toLocaleString()} changed cell${inputMaster.changeCount === 1 ? "" : "s"} found in the uploaded Master Sheet.`
                        : "No value or formula changes found; the uploaded Master Sheet matches the generated baseline."}
                      {inputMaster.changesTruncated ? " Detailed list is capped at 2,000 cells." : ""}
                      {" "}The Client File will use this reviewed workbook.
                    </p>
                    {inputMaster.changes.length ? (
                      <ul className="mt-2 grid gap-x-6 text-xs sm:grid-cols-2">
                        {inputMaster.changes.slice(0, 20).map((change) => (
                          <li key={`${change.sheet}!${change.cell}`} className="flex min-w-0 justify-between gap-3 border-b border-line py-1">
                            <span className="shrink-0 font-medium">{change.sheet}!{change.cell}</span>
                            <span className="truncate text-right text-muted" title={`${change.before} → ${change.after}`}>
                              {change.before} → {change.after}
                            </span>
                          </li>
                        ))}
                      </ul>
                    ) : null}
                    {inputMaster.changeCount > 20 ? (
                      <p className="mt-1 text-xs text-muted">Showing the first 20 detected changes.</p>
                    ) : null}
                  </>
                ) : (
                  <p className="mt-2 rounded-md bg-pine-soft px-3 py-2 text-sm text-pine">
                    No reviewed Input Master Sheet uploaded; the Client File will use the latest automation-generated master.
                  </p>
                )}
              </>
            ) : null}
          </Panel>
          <ClientFilePreview file={clientPreview} fileName={clientFile?.name ?? ""} />
        </>
      ) : null}
    </div>
  );
}
