import { buildD2cMonth, D2C_LAST_BUILT_MONTH, saveD2cMonth } from "@/lib/d2c/months";
import { parseExpertFile } from "./parse";
import { useDelhivery } from "./store";

export interface IngestResult {
  month: string;
  expertTotal: number;
  /** null when the file has no account (`cl`) column or the month is already built into D2C Analysis. */
  d2c: { added: boolean; note: string };
}

/**
 * One Delhivery raw Expert file -> every tab: saves the upload (Main Output, Player-wise, Supply x Demand read it)
 * and adds the month to D2C Analysis when it is after the dashboard's built-in months.
 */
export async function ingestDelhiveryFile(file: File, fallbackMonth: string): Promise<IngestResult> {
  const parsed = parseExpertFile(await file.arrayBuffer(), file.name);
  const month = parsed.month ?? fallbackMonth;
  const { accounts, ...upload } = parsed;
  useDelhivery.getState().save(month, upload);
  const expertTotal = Object.values(upload.clients).reduce((a, c) => a + c.total, 0);

  let d2c: IngestResult["d2c"];
  if (!accounts) d2c = { added: false, note: "D2C Analysis not updated: the file has no account (cl) column." };
  else if (month <= D2C_LAST_BUILT_MONTH) d2c = { added: false, note: "D2C Analysis already holds this month from the original build; left unchanged." };
  else {
    try {
      saveD2cMonth(month, await buildD2cMonth(accounts, file.name));
      d2c = { added: true, note: "Added to D2C Analysis." };
    } catch (e) {
      d2c = { added: false, note: `D2C Analysis not updated: ${e instanceof Error ? e.message : String(e)}` };
    }
  }
  return { month, expertTotal, d2c };
}
