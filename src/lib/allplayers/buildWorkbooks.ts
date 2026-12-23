import { createServerFn } from "@tanstack/react-start";
import type { WorkbookSpec } from "./workbooks";

export interface BuildWorkbooksInput {
  spec: WorkbookSpec;
  inputFileName: string;
  inputFileB64: string;
  masterName: string;
  masterB64: string;
}

export interface BuildWorkbooksResult {
  ok: boolean;
  error?: string;
  folder?: string;
  log?: string[];
  checks?: Record<string, number | string | null | Record<string, number>>;
  failedCells?: string[];
  files?: { name: string; b64: string }[];
}

/**
 * Runs on the laptop that serves the portal: adds the month to the Logistics Demand file and the
 * E-Logistics Data Model with Excel (hidden, separate instance, copies only) and links the master's
 * player totals to the new Data Model column. Outputs go to 03_Outputs/Monthly Run/<Mon'YY>/.
 */
export const buildMonthWorkbooks = createServerFn({ method: "POST" })
  .inputValidator((d: BuildWorkbooksInput) => d)
  .handler(async ({ data }): Promise<BuildWorkbooksResult> => {
    const fs = await import("node:fs");
    const path = await import("node:path");
    const { execFile } = await import("node:child_process");
    const root = process.cwd();
    const { spec } = data;
    const tag = spec.label.replace("'", ""); // Nov26
    const prevTag = spec.prevLabel.replace("'", "");
    const runDir = (lab: string) => path.join(root, "03_Outputs", "Monthly Run", lab);
    const outDir = runDir(spec.label);
    fs.mkdirSync(outDir, { recursive: true });

    // keep the uploaded input in the project's monthly-input folder (never overwrite a different file)
    const inDir = path.join(root, "01_Inputs", "Monthly Input - Elogistics data format");
    const baseDir = path.join(root, "01_Inputs", "Demand & Masters");
    fs.mkdirSync(inDir, { recursive: true });
    const inputBuf = Buffer.from(data.inputFileB64, "base64");
    let inputPath = path.join(inDir, path.basename(data.inputFileName));
    if (fs.existsSync(inputPath) && !fs.readFileSync(inputPath).equals(inputBuf)) {
      inputPath = inputPath.replace(/\.xlsx$/i, ` (portal ${new Date().toISOString().slice(0, 10)}).xlsx`);
    }
    if (!fs.existsSync(inputPath)) fs.writeFileSync(inputPath, inputBuf);

    // bases: last month's outputs when they exist, else the finalised files in the project
    const prevDir = runDir(spec.prevLabel);
    const pick = (a: string, b: string) => (fs.existsSync(a) ? a : b);
    const demandBase = pick(path.join(prevDir, `Logistics Demand_FY26 - ${prevTag}.xlsx`), path.join(baseDir, "Logistics Demand_FY26.xlsx"));
    const dmBase = pick(path.join(prevDir, `eLogistics Datamodel_Final - ${prevTag}.xlsx`), path.join(root, "02_Data Model", "eLogistics Datamodel_Final.xlsx"));

    const masterIn = path.join(outDir, `~portal master ${tag}.xlsx`);
    fs.writeFileSync(masterIn, Buffer.from(data.masterB64, "base64"));
    const full = {
      ...spec,
      demandBase,
      dmBase,
      sxdV2File: path.join(root, "02_Data Model", "eLogistics Datamodel_Final_SxD_v2.xlsx"),
      inputFile: inputPath,
      outDir,
      demandOutName: `Logistics Demand_FY26 - ${tag}.xlsx`,
      dmOutName: `eLogistics Datamodel_Final - ${tag}.xlsx`,
      masterIn,
      masterOutName: data.masterName,
    };
    const specPath = path.join(outDir, `~spec ${tag}.json`);
    fs.writeFileSync(specPath, JSON.stringify(full, null, 1));
    const script = path.join(root, "05_Scripts", "python", "main_output", "build_month_workbooks.py");

    const runOnce = (): Promise<string> =>
      new Promise((resolve) => {
        execFile("python", ["-I", script, specPath], { cwd: root, timeout: 15 * 60 * 1000, maxBuffer: 20 * 1024 * 1024, windowsHide: true }, (_err, out, errOut) =>
          resolve(String(out || errOut || "")),
        );
      });
    // A hidden Excel can drop its connection (busy laptop, another Excel open). The script always starts again from
    // fresh copies of the bases, so one automatic retry with a new Excel is safe.
    let stdout = await runOnce();
    const comDrop = /com_error|disconnected|0x800a01a8|-2147417848|-2147023170|RPC server/i;
    if (!/"ok": true/.test(stdout.trim().split(/\r?\n/).pop() ?? "") && comDrop.test(stdout)) {
      await new Promise((r) => setTimeout(r, 4000));
      stdout = await runOnce();
    }
    fs.rmSync(masterIn, { force: true });
    const last = stdout.trim().split(/\r?\n/).pop() ?? "";
    let res: { ok: boolean; error?: string; demand?: string; dm?: string; master?: string; log?: string[]; checks?: BuildWorkbooksResult["checks"]; failedCells?: string[] };
    try {
      res = JSON.parse(last);
    } catch {
      return { ok: false, error: `Excel step failed: ${stdout.slice(-800) || "no output"}` };
    }
    if (!res.ok) return { ok: false, error: res.error };
    fs.rmSync(specPath, { force: true });
    const files = [res.master, res.demand, res.dm]
      .filter((f): f is string => Boolean(f))
      .map((f) => ({ name: path.basename(f), b64: fs.readFileSync(f).toString("base64") }));
    return {
      ok: true,
      folder: path.relative(root, outDir),
      log: [`Bases: ${path.relative(root, demandBase)} · ${path.relative(root, dmBase)}`, `Input kept: ${path.relative(root, inputPath)}`, ...(res.log ?? [])],
      checks: res.checks,
      failedCells: res.failedCells,
      files,
    };
  });

/** Opens a month's output folder (inside 03_Outputs only) in Windows Explorer on the laptop that runs the portal. */
export const openOutputFolder = createServerFn({ method: "POST" })
  .inputValidator((d: { folder: string }) => d)
  .handler(async ({ data }) => {
    const path = await import("node:path");
    const { execFile } = await import("node:child_process");
    const root = process.cwd();
    const target = path.resolve(root, data.folder);
    if (!target.startsWith(path.join(root, "03_Outputs"))) return { ok: false };
    execFile("explorer.exe", [target], { windowsHide: false }, () => undefined);
    return { ok: true };
  });
