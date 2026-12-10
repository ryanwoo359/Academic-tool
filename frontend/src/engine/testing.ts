// Helpers for the engine's tests: make small workbooks and read files back.
import ExcelJS from "exceljs";

import { activeSheet, cellValue, fillColor, loadWorkbook } from "./excel";
import type { CellValue } from "./values";

export type RowValues = (string | number | boolean | null)[];

/** An .xlsx file with these rows on its first sheet. `edit` can style it before saving. */
export async function makeXlsx(rows: RowValues[], edit?: (ws: ExcelJS.Worksheet) => void): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("Sheet");
  rows.forEach((row, r) => row.forEach((v, c) => {
    if (v === null) return;
    ws.getCell(r + 1, c + 1).value = typeof v === "string" && v.startsWith("=") ? { formula: v.slice(1) } as ExcelJS.CellFormulaValue : v;
  }));
  edit?.(ws);
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

/** The first sheet of a file. */
export async function readXlsx(data: Uint8Array): Promise<ExcelJS.Worksheet> {
  return activeSheet(await loadWorkbook(data));
}

export const value = (ws: ExcelJS.Worksheet, row: number, col: number): CellValue => cellValue(ws.getCell(row, col));

/** One row's values from column `from` to `to`. */
export function rowValues(ws: ExcelJS.Worksheet, row: number, from = 1, to = ws.getRow(row).cellCount): CellValue[] {
  return Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => value(ws, row, from + i));
}

/** All values, row by row, trimmed to the cells that exist. */
export function allValues(ws: ExcelJS.Worksheet): CellValue[][] {
  const out: CellValue[][] = [];
  ws.eachRow({ includeEmpty: true }, (_row, n) => { out[n - 1] = rowValues(ws, n); });
  return Array.from(out, (r) => r ?? []);
}

export const headers = (ws: ExcelJS.Worksheet) => rowValues(ws, 1);

/** The conditional format Excel would apply to a cell, if any: the first rule (in priority order)
 *  of a format covering it whose formula holds. Understands the formulas the app writes
 *  (AND, ISNUMBER, comparisons), with the format's top-left cell standing for this cell. */
function ruleFor(ws: ExcelJS.Worksheet, address: string): Partial<ExcelJS.Style> | null {
  const cell = ws.getCell(address);
  const value = cellValue(cell);
  // ExcelJS keeps a sheet's conditional formats here (not in its types)
  const formats = (ws as unknown as { conditionalFormattings?: ExcelJS.ConditionalFormattingOptions[] }).conditionalFormattings ?? [];
  for (const cf of formats) {
    const [from, to = from] = cf.ref.split(":");
    const [a, b] = [ws.getCell(from), ws.getCell(to)];
    if (cell.col < a.col || cell.col > b.col || +cell.row < +a.row || +cell.row > +b.row) continue;
    for (const rule of [...cf.rules].sort((x, y) => x.priority - y.priority)) {
      const formula = String((rule as { formulae?: unknown[] }).formulae?.[0] ?? "");
      const js = formula
        .split(from).join(JSON.stringify(value ?? null))
        .replace(/(?<![<>])=/g, "===")
        .replace(/AND\(/g, "and(").replace(/ISNUMBER\(/g, "isnum(");
      const holds = new Function("and", "isnum", `return ${js};`)(
        (...xs: boolean[]) => xs.every(Boolean), (x: unknown) => typeof x === "number");
      if (holds) return rule.style ?? null;
    }
  }
  return null;
}

/** The fill a cell shows in Excel ("C6EFCE"): from a conditional format, else its own fill. */
export function fillOf(ws: ExcelJS.Worksheet, address: string): string | null {
  const f = ruleFor(ws, address)?.fill as ExcelJS.FillPattern | undefined;
  return f?.bgColor?.argb?.slice(-6).toUpperCase() ?? fillColor(ws.getCell(address));
}

/** The text color a cell shows in Excel ("006100"), the same way. */
export function inkOf(ws: ExcelJS.Worksheet, address: string): string | null {
  const color = ruleFor(ws, address)?.font?.color?.argb ?? ws.getCell(address).font?.color?.argb;
  return color ? color.slice(-6).toUpperCase() : null;
}
