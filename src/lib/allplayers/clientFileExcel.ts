import { createServerFn } from "@tanstack/react-start";

export interface ClientFileExcelInput {
  masterName: string;
  masterB64: string;
}

export interface ClientFileExcelResult {
  ok: boolean;
  error?: string;
  month?: string;
  fileName?: string;
  b64?: string;
  folder?: string;
  log?: string[];
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
function prevLabel(label: string) {
  const m = MONTHS.indexOf(label.slice(0, 3));
  const yy = Number(label.slice(-2));
  return m === 0 ? `Dec'${String(yy - 1).padStart(2, "0")}` : `${MONTHS[m - 1]}'${label.slice(-2)}`;
}

/**
 * Client File built with Excel on the laptop that serves the portal (hidden, separate instance):
 * the month's client template + the master's tabs inside it, so charts and pictures survive.
 * A missing month template is rolled forward from the previous month's one first.
 */
export const buildClientFileExcel = createServerFn({ method: "POST" })
  .inputValidator((d: ClientFileExcelInput) => d)
  .handler(async ({ data }): Promise<ClientFileExcelResult> => {
    const fs = await import("node:fs");
    const path = await import("node:path");
    const { execFile } = await import("node:child_process");
    const { detectMasterMonth } = await import("./clientFile");
    const root = process.cwd();
    const scripts = path.join(root, "05_Scripts", "python", "main_output");
    const refDir = path.join(root, "public", "reference");
    const run = (args: string[]) =>
      new Promise<{ ok: boolean; error?: string; log?: string[] }>((resolve) => {
        execFile("python", ["-I", ...args], { cwd: root, timeout: 20 * 60 * 1000, maxBuffer: 20 * 1024 * 1024, windowsHide: true }, (_e, out, errOut) => {
          const text = String(out || errOut || "");
          try {
            resolve(JSON.parse(text.trim().split(/\r?\n/).pop() ?? ""));
          } catch {
            resolve({ ok: false, error: text.slice(-800) || "no output from Excel step" });
          }
        });
      });

    const buf = Buffer.from(data.masterB64, "base64");
    const month = (await detectMasterMonth(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer)) ?? "Oct'26";
    const template = (lab: string) => path.join(refDir, `WF_Bluedart_${lab} VF_hu.xlsx`);
    const log: string[] = [];

    // roll templates forward until this month's exists (at most 24 steps back)
    const chain: string[] = [];
    let lab = month;
    while (!fs.existsSync(template(lab)) && chain.length < 24) {
      chain.unshift(lab);
      lab = prevLabel(lab);
    }
    if (!fs.existsSync(template(lab))) return { ok: false, error: `No client template found for ${month} or the months before it.` };
    for (const next of chain) {
      const prev = prevLabel(next);
      const r = await run([path.join(scripts, "roll_client_template.py"), template(prev), template(next), prev, next]);
      if (!r.ok) return { ok: false, error: `Could not add ${next} to the client template: ${r.error}` };
      log.push(`Client template rolled ${prev} → ${next}`);
    }

    const tag = month.replace("'", "");
    const outDir = path.join(root, "03_Outputs", "Monthly Run", month);
    fs.mkdirSync(outDir, { recursive: true });
    const stem = data.masterName.replace(/\.xlsx$/i, "").replace(/ - All players .*$/i, "");
    const fileName = `${stem} - Client File ${tag}.xlsx`;
    const masterIn = path.join(outDir, `~client master ${tag}.xlsx`);
    fs.writeFileSync(masterIn, buf);
    const out = path.join(outDir, fileName);
    // Excel can be briefly busy right after the Data Model step: one retry after a pause
    let r = await run([path.join(scripts, "build_client_file.py"), template(month), masterIn, out]);
    if (!r.ok) {
      log.push(`First Excel attempt failed: ${r.error}`);
      await new Promise((res) => setTimeout(res, 5000));
      r = await run([path.join(scripts, "build_client_file.py"), template(month), masterIn, out]);
    }
    try {
      fs.rmSync(masterIn, { force: true });
    } catch {
      // still locked by Excel for a moment: try again shortly
      setTimeout(() => fs.rmSync(masterIn, { force: true }), 15000);
    }
    // client copy = values only (no formulas, no links, no hidden master tabs), like Ctrl+C → Paste Values
    if (r.ok) {
      const linked = path.join(outDir, `~client linked ${tag}.xlsx`);
      fs.renameSync(out, linked);
      const fin = await run([path.join(scripts, "finalize_client_file.py"), linked, out]);
      fs.rmSync(linked, { force: true });
      if (!fin.ok) r = { ok: false, error: `values-only step: ${fin.error}` };
      else r.log = [...(r.log ?? []), ...(fin.log ?? [])];
    }
    if (!r.ok) {
      fs.rmSync(out, { force: true });
      fs.writeFileSync(path.join(outDir, `~client file error ${tag}.txt`), [...log, String(r.error)].join("\n"));
      return { ok: false, error: r.error };
    }
    return {
      ok: true,
      month,
      fileName,
      b64: fs.readFileSync(out).toString("base64"),
      folder: path.relative(root, outDir),
      log: [...log, ...(r.log ?? [])],
    };
  });
