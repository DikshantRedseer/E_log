import { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { Panel } from "@/components/player-ui";

interface PreviewCell {
  address: string;
  text: string;
  formula?: string;
}

interface SheetPreview {
  name: string;
  hidden: boolean;
  rows: PreviewCell[][];
  columns: number;
  rowCount: number;
}

const INITIAL_SHEET = "Demand Side Dashboard- Oct'26";
const PREVIEW_ROWS = 30;
const PREVIEW_COLUMNS = 20;

function readPreview(file: ArrayBuffer): SheetPreview[] {
  const workbook = XLSX.read(file, { type: "array", cellFormula: true, cellStyles: false });
  return workbook.SheetNames.map((name, index) => {
    const worksheet = workbook.Sheets[name];
    const range = XLSX.utils.decode_range(worksheet["!ref"] ?? "A1:A1");
    const maxRow = Math.min(range.e.r, range.s.r + PREVIEW_ROWS - 1);
    const maxColumn = Math.min(range.e.c, range.s.c + PREVIEW_COLUMNS - 1);
    const rows: PreviewCell[][] = [];

    for (let row = range.s.r; row <= maxRow; row++) {
      const cells: PreviewCell[] = [];
      for (let column = range.s.c; column <= maxColumn; column++) {
        const address = XLSX.utils.encode_cell({ r: row, c: column });
        const cell = worksheet[address];
        if (!cell) continue;
        const text = cell.w ?? (cell.v == null ? "" : String(cell.v));
        if (!text && !cell.f) continue;
        cells.push({ address, text, formula: cell.f });
      }
      if (cells.length) rows.push(cells);
    }

    return {
      name,
      hidden: workbook.Workbook?.Sheets?.[index]?.Hidden === 1,
      rows,
      columns: maxColumn - range.s.c + 1,
      rowCount: range.e.r - range.s.r + 1,
    };
  });
}

export function ClientFilePreview({ file, fileName }: { file: ArrayBuffer | null; fileName: string }) {
  const [selectedSheet, setSelectedSheet] = useState(INITIAL_SHEET);
  const sheets = useMemo(() => (file ? readPreview(file) : []), [file]);
  const sheet = sheets.find((item) => item.name === selectedSheet) ?? sheets.find((item) => item.name === INITIAL_SHEET) ?? sheets[0];

  if (!file || !sheet) return null;

  return (
    <Panel
      kicker="CLIENT FILE · IN-PORTAL PREVIEW"
      title="October client workbook"
      action={
        <label className="flex items-center gap-2 text-sm">
          Sheet
          <select
            className="max-w-[min(60vw,22rem)] rounded-md border border-line bg-surface px-2 py-2"
            value={sheet.name}
            onChange={(event) => setSelectedSheet(event.target.value)}
          >
            {sheets.map((item) => (
              <option key={item.name} value={item.name}>
                {item.name}{item.hidden ? " · hidden in Excel" : ""}
              </option>
            ))}
          </select>
        </label>
      }
    >
      <p className="mb-2 text-sm text-muted">
        {fileName} · {sheet.rowCount} rows · showing up to {PREVIEW_ROWS} rows and {PREVIEW_COLUMNS} columns. Formula cells display their saved workbook result.
      </p>
      <div className="max-h-[34rem] overflow-auto rounded-md border border-line">
        <table className="w-full min-w-max border-collapse text-left text-xs">
          <tbody>
            {sheet.rows.map((row, rowIndex) => (
              <tr key={`${sheet.name}-${rowIndex}`} className="border-b border-line last:border-0">
                {row.map((cell) => (
                  <td
                    key={cell.address}
                    title={cell.formula ? `=${cell.formula}` : cell.address}
                    className="max-w-64 border-r border-line px-2 py-1.5 align-top last:border-r-0"
                  >
                    <span className="mb-0.5 block font-mono text-[10px] text-muted">{cell.address}</span>
                    <span className="whitespace-pre-wrap">{cell.text}</span>
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </Panel>
  );
}
