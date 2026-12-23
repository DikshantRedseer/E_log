import { writeMonthIntoMaster, type MasterWriteResult } from "@/lib/players/master";
import type { MonthResult } from "./engine";

/** Delhivery tab: derived rows are written as the master's own formulas; inputs as values. */
export function delhiveryFormulas(T: string, P: string): Record<number, string> {
  return {
    8: `1-SUM(${T}6:${T}7)`,
    11: `1-SUM(${T}9:${T}10)`,
    13: `1-${T}12`,
    17: `1-SUM(${T}14:${T}16)`,
    // Row 18 (revenue per shipment) is the input; yields reconcile to it at the new weight mix.
    34: `${P}34*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    35: `${P}35*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    36: `${P}36*${T}$18/SUMPRODUCT(${P}$34:${P}$36,${T}$6:${T}$8)`,
    44: `${T}18`,
    19: `${T}18*${T}22/10`,
    20: `${T}22-${T}21`,
    21: `${T}5*${T}22`,
    23: `${T}22/${T}30`,
    24: `${T}38*${T}22`,
    25: `${T}22-${T}24`,
    30: `DAY(EOMONTH(DATE(RIGHT(${T}$1,2)+2000,MONTH(1&LEFT(${T}$1,3)),1),0))`,
    32: `(${T}18-1.2)*${T}20`,
    39: `1-${T}38`,
    41: `${T}43*${T}22/10`,
    42: `${T}41-${T}19`,
    43: `SUMPRODUCT(${T}34:${T}36,${T}6:${T}8)`,
    45: `${T}$22*${T}6`,
    46: `${T}$22*${T}7`,
    47: `${T}$22*${T}8`,
  };
}

export function writeDelhiveryIntoMaster(result: MonthResult, master: ArrayBuffer, masterName: string): Promise<MasterWriteResult> {
  return writeMonthIntoMaster({ sheet: "Delhivery", month: result.month, values: result.values, formulas: delhiveryFormulas, lastRow: 47 }, master, masterName);
}
