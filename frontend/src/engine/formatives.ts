// Formatives: drop unneeded columns, clean text, combine split columns, wrap and fit cells.
//
// Every sheet in the workbook is processed. Removing a column only shifts the
// columns after it left, and every value stays under its own header. The one
// move: some exports split a column in two under the exact same header, with
// each row's value in one of them and the other cell blank. Those are combined
// into the first of them (see mergeDuplicateColumns).

import ExcelJS from "exceljs";

import { readCsv, sheetTitle } from "./csv";
import {
  activeSheet, cellValue, clone, deleteColumn, fitColumnWidths, loadWorkbook, newWorkbook, outputFilename, restyle, sheetSize,
  styleHeaderRow, workbookBytes, type Workbook, type Worksheet,
} from "./excel";
import { cleanText } from "./text";
import { type CellValue, isBlank, isEmpty, normalizeHeader, valueText } from "./values";

/** Columns removed when their header (first cell) matches (via normalizeHeader). */
export const REMOVE_COLUMNS = new Set([
  "itemid", "itemtype", "id", "sectionids", "sectionnames", "submitted", "elapsedtime", "attempt",
]);
export const MIN_WIDTH = 10, MAX_WIDTH = 60; // Excel column widths (roughly characters)
const PX_PER_CHAR = 7.5, CELL_PADDING_PX = 24; // converts Excel widths for the on-screen preview

export interface SheetCheck {
  sheet: string;
  before: number; // filled cells after column removal, before cleaning
  after: number; // filled cells after cleaning
  emptied: number; // cells that held nothing but tags / spaces
}

export interface MergedColumn {
  sheet: string;
  header: string;
  count: number; // how many columns had this header
  conflicts: number[]; // sheet rows where more than one held different values
}

export interface FormativeResult {
  id: number; // which upload this is
  name: string; // the download's file name
  sourceName: string;
  data: Uint8Array;
  removed: string[];
  cleaned: number;
  checks: SheetCheck[];
  rows: string[][]; // preview of the first sheet, as text
  widths: number[]; // its column widths (Excel units)
  mismatched: number[]; // CSV lines with the wrong number of cells
  merged: MergedColumn[]; // duplicate columns combined
}

/** Preview column widths in pixels, matching the Excel column widths. */
export function previewColPx(widths: number[]): number[] {
  return widths.map((w) => Math.round((w || MIN_WIDTH) * PX_PER_CHAR) + CELL_PADDING_PX);
}

function eachCell(ws: Worksheet, fn: (cell: ExcelJS.Cell, row: number, col: number) => void): void {
  const { rows, cols } = sheetSize(ws);
  for (let r = 1; r <= rows; r++) for (let c = 1; c <= cols; c++) fn(ws.getCell(r, c), r, c);
}

/** Delete columns whose header is in REMOVE_COLUMNS; return their names. */
function removeColumns(ws: Worksheet): string[] {
  const removed: string[] = [];
  for (let col = sheetSize(ws).cols; col >= 1; col--) { // right to left so numbers stay valid
    const header = cellValue(ws.getCell(1, col));
    if (header !== null && REMOVE_COLUMNS.has(normalizeHeader(header))) {
      removed.unshift(valueText(header).trim());
      deleteColumn(ws, col);
    }
  }
  return removed;
}

function countFilled(ws: Worksheet): number {
  let n = 0;
  eachCell(ws, (cell) => { if (!isEmpty(cellValue(cell))) n++; });
  return n;
}

/** Clean every text cell (formulas are left alone). Returns the number changed and a check. */
function cleanCells(ws: Worksheet): [number, SheetCheck] {
  const before = countFilled(ws);
  let changed = 0, emptied = 0;
  eachCell(ws, (cell) => {
    if (cell.type === ExcelJS.ValueType.Formula || cell.type === ExcelJS.ValueType.Merge) return;
    const v = cellValue(cell);
    if (typeof v !== "string") return;
    const cleaned = cleanText(v);
    if (cleaned === v) return;
    changed++;
    if (!cleaned && v.trim()) emptied++;
    const link = cell.value as ExcelJS.CellHyperlinkValue;
    if (cleaned && link && typeof link === "object" && "hyperlink" in link) cell.value = { ...link, text: cleaned };
    else cell.value = cleaned || null;
  });
  return [changed, { sheet: ws.name, before, after: countFilled(ws), emptied }];
}

/** Same value? (1 and 1.0 are the same; dates by their time.) */
function valueKey(v: CellValue): string {
  return v instanceof Date ? `d${v.getTime()}` : `${typeof v}:${String(v)}`;
}

/** Combine columns with exactly the same header into the first of them.
 *  Each row keeps the value that is filled in. If several are filled with the same
 *  value it's kept once; if they differ (unexpected), nothing is lost: they're kept
 *  one under the other and the row is reported as a conflict. */
function mergeDuplicateColumns(ws: Worksheet): MergedColumn[] {
  const { rows, cols } = sheetSize(ws);
  const groups = new Map<string, number[]>();
  for (let col = 1; col <= cols; col++) {
    const header = cellValue(ws.getCell(1, col));
    if (isBlank(header)) continue;
    const key = valueText(header).trim();
    groups.set(key, [...(groups.get(key) ?? []), col]);
  }

  const merged: MergedColumn[] = [], drop: number[] = [];
  groups.forEach((group, header) => {
    if (group.length < 2) return;
    const info: MergedColumn = { sheet: ws.name, header, count: group.length, conflicts: [] };
    for (let row = 2; row <= rows; row++) {
      const found: { key: string; value: ExcelJS.CellValue; text: string }[] = [];
      for (const col of group) {
        const cell = ws.getCell(row, col);
        const v = cellValue(cell);
        if (isBlank(v) || found.some((f) => f.key === valueKey(v))) continue;
        found.push({ key: valueKey(v), value: cell.type === ExcelJS.ValueType.Merge ? v : cell.value, text: valueText(v) });
      }
      if (found.length > 1) info.conflicts.push(row);
      ws.getCell(row, group[0]).value = found.length > 1 ? found.map((f) => f.text).join("\n")
        : found.length ? found[0].value : null;
    }
    merged.push(info);
    drop.push(...group.slice(1));
  });
  for (const col of drop.sort((a, b) => b - a)) deleteColumn(ws, col); // right to left
  return merged;
}

/** Bold, shaded header row; wrap text, top-align, size columns to their text, auto-fit rows. */
function formatCells(ws: Worksheet): void {
  const { rows, cols } = sheetSize(ws);
  if (rows >= 1 && Array.from({ length: cols }, (_, i) => cellValue(ws.getCell(1, i + 1))).some((v) => !isBlank(v))) {
    styleHeaderRow(ws, 1, cols);
  }
  eachCell(ws, (cell) => {
    restyle(cell, { alignment: { ...clone(cell.alignment ?? {}), wrapText: true, vertical: "top" } });
  });
  fitColumnWidths(ws, MIN_WIDTH, MAX_WIDTH);
  // Clear fixed row heights so Excel fits each row to its wrapped text.
  // (A fixed height cuts responses off so they look missing.)
  ws.eachRow({ includeEmpty: true }, (row) => { row.height = undefined as unknown as number; });
}

export async function cleanWorkbook(wb: Workbook): Promise<Omit<FormativeResult, "id" | "name" | "sourceName" | "mismatched">> {
  const removed: string[] = [], checks: SheetCheck[] = [], merged: MergedColumn[] = [];
  let cleaned = 0;
  for (const ws of wb.worksheets) {
    removed.push(...removeColumns(ws));
    const [changed, check] = cleanCells(ws);
    cleaned += changed;
    checks.push(check);
    merged.push(...mergeDuplicateColumns(ws)); // after cleaning, so "<p></p>" counts as blank
    formatCells(ws);
  }
  const ws = activeSheet(wb);
  const { rows, cols } = sheetSize(ws);
  const preview: string[][] = [];
  for (let r = 1; r <= rows; r++) {
    preview.push(Array.from({ length: cols }, (_, i) => valueText(cellValue(ws.getCell(r, i + 1)))));
  }
  return {
    data: await workbookBytes(wb),
    removed, cleaned, checks, merged,
    rows: preview,
    widths: Array.from({ length: cols }, (_, i) => ws.getColumn(i + 1).width ?? MIN_WIDTH),
  };
}

/** A CSV as a workbook with one sheet named after the file. */
function csvWorkbook(data: Uint8Array, filename: string): { wb: Workbook; mismatched: number[] } {
  const { rows, mismatched } = readCsv(data);
  const wb = newWorkbook();
  const ws = wb.addWorksheet(sheetTitle(filename));
  rows.forEach((row, r) => row.forEach((v, c) => { ws.getCell(r + 1, c + 1).value = v; }));
  return { wb, mismatched };
}

let uploads = 0;

/** Clean an uploaded .xlsx / .xlsm or .csv file. */
export async function cleanUpload(data: Uint8Array, filename: string): Promise<FormativeResult> {
  let wb: Workbook, mismatched: number[] = [];
  if (filename.toLowerCase().endsWith(".csv")) ({ wb, mismatched } = csvWorkbook(data, filename));
  else wb = await loadWorkbook(data);
  const result = await cleanWorkbook(wb);
  return { ...result, id: ++uploads, name: outputFilename(filename, "_cleaned"), sourceName: filename, mismatched };
}
