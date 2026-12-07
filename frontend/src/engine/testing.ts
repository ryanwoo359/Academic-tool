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

export const fillOf = (ws: ExcelJS.Worksheet, address: string) => fillColor(ws.getCell(address));
