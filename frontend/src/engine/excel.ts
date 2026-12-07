// Reading and writing Excel files (ExcelJS), and the styling shared by both tools.
import ExcelJS from "exceljs";

import { type CellValue, charCount, valueText } from "./values";

export type Workbook = ExcelJS.Workbook;
export type Worksheet = ExcelJS.Worksheet;
export type Cell = ExcelJS.Cell;

export const XLSX_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

export async function loadWorkbook(data: ArrayBuffer | Uint8Array): Promise<Workbook> {
  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.load(data as ArrayBuffer);
  } catch (e) {
    throw new Error(`This doesn't look like an Excel (.xlsx) file, or it's damaged (${(e as Error).message}).`);
  }
  if (!wb.worksheets.length) throw new Error("The workbook has no sheets.");
  return wb;
}

export function newWorkbook(): Workbook {
  const wb = new ExcelJS.Workbook();
  wb.creator = "UCSF Tool";
  return wb;
}

export async function workbookBytes(wb: Workbook): Promise<Uint8Array> {
  // Formulas are saved without results; Excel works them out when the file opens.
  wb.calcProperties = { ...wb.calcProperties, fullCalcOnLoad: true };
  return new Uint8Array(await wb.xlsx.writeBuffer());
}

/** The sheet Excel opens on (the "active" tab). */
export function activeSheet(wb: Workbook): Worksheet {
  const tab = wb.views?.[0]?.activeTab ?? 0;
  return wb.worksheets[tab] ?? wb.worksheets[0];
}

/** "scores.csv" + "_cleaned" -> "scores_cleaned.xlsx". */
export function outputFilename(uploadName: string, suffix: string): string {
  const dot = uploadName.lastIndexOf(".");
  return (dot > 0 ? uploadName.slice(0, dot) : uploadName) + `${suffix}.xlsx`;
}

// --------------------------------------------------------------------------
// Values
// --------------------------------------------------------------------------
/** A cell's value as plain data. Formulas become "=..." text, rich text and links their
 *  text, errors their code (#N/A). The hidden cells of a merged range are empty. */
export function cellValue(cell: Cell): CellValue {
  const t = cell.type;
  if (t === ExcelJS.ValueType.Merge || t === ExcelJS.ValueType.Null) return null;
  if (t === ExcelJS.ValueType.Formula) return `=${cell.formula ?? ""}`;
  const v = cell.value as unknown;
  if (v === null || v === undefined) return null;
  if (typeof v === "string" || typeof v === "number" || typeof v === "boolean" || v instanceof Date) return v;
  return plainText(v);
}

/** Rich text, a link or an error code as plain text. */
function plainText(v: unknown): string {
  const o = v as { richText?: { text: string }[]; text?: unknown; error?: string } | null;
  if (o === null || typeof o !== "object") return String(v ?? "");
  if (o.richText) return o.richText.map((r) => r.text).join("");
  if (o.error) return o.error;
  if (o.text !== undefined) return plainText(o.text);
  return String(v);
}

/** Largest row and column with a cell in them (cells with only formatting count too). */
export function sheetSize(ws: Worksheet): { rows: number; cols: number } {
  let rows = 0, cols = 0;
  ws.eachRow({ includeEmpty: true }, (row, n) => {
    if (row.cellCount > 0) {
      rows = Math.max(rows, n);
      cols = Math.max(cols, row.cellCount);
    }
  });
  return { rows, cols };
}

/** Every value in the sheet: values[row - 1][col - 1], padded to the sheet's size. */
export function readValues(ws: Worksheet): { values: CellValue[][]; rows: number; cols: number } {
  const { rows, cols } = sheetSize(ws);
  const values: CellValue[][] = [];
  for (let r = 1; r <= rows; r++) {
    const row = ws.getRow(r);
    const out: CellValue[] = new Array(cols).fill(null);
    if (row.cellCount) {
      for (let c = 1; c <= Math.min(cols, row.cellCount); c++) out[c - 1] = cellValue(row.getCell(c));
    }
    values.push(out);
  }
  return { values, rows, cols };
}

/** Plain formulas everywhere: a shared formula's copies get their own formula text,
 *  so cells can be moved without breaking them. */
export function unshareFormulas(ws: Worksheet): void {
  ws.eachRow({ includeEmpty: true }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      if (cell.type !== ExcelJS.ValueType.Formula) return;
      const v = cell.value as ExcelJS.CellFormulaValue & { sharedFormula?: string; shareType?: string };
      if (v.sharedFormula || v.shareType) cell.value = { formula: cell.formula, result: cell.result } as ExcelJS.CellFormulaValue;
    });
  });
}

// --------------------------------------------------------------------------
// Styles. ExcelJS can share one style object between cells, so styles are always
// replaced with new objects, never changed in place.
// --------------------------------------------------------------------------
export const clone = <T>(v: T): T => (v === undefined ? v : JSON.parse(JSON.stringify(v)));

export const argb = (rgb: string) => `FF${rgb}`;

export function solidFill(rgb: string): ExcelJS.FillPattern {
  return { type: "pattern", pattern: "solid", fgColor: { argb: argb(rgb) }, bgColor: { argb: argb(rgb) } };
}

/** The fill color of a cell ("C6EFCE"), if it has a solid fill. */
export function fillColor(cell: Cell): string | null {
  const f = cell.fill as ExcelJS.FillPattern | undefined;
  if (!f || f.type !== "pattern" || f.pattern !== "solid") return null;
  const color = f.fgColor?.argb;
  return color ? color.slice(-6).toUpperCase() : null;
}

/** Change part of a cell's style. The cell gets its own style object first: ExcelJS shares
 *  one between cells that look the same, so changing it in place would change them all. */
export function restyle(cell: Cell, patch: Partial<ExcelJS.Style>): void {
  cell.style = { ...cell.style, ...patch };
}

export function setBold(cell: Cell): void {
  restyle(cell, { font: { ...clone(cell.font ?? {}), bold: true } });
}

export const HEADER_COLOR = "E2E8F0"; // light gray-blue behind header rows in downloaded files
const HEADER_BORDER_COLOR = "94A3B8"; // a darker gray, so each header cell is outlined
const DEFAULT_FONT = { name: "Calibri", size: 11, family: 2, scheme: "minor" } as const;

/** A header row in bold on a light background, each cell outlined, across every column.
 *  The cells' other font settings (font, size, color) are kept. */
export function styleHeaderRow(ws: Worksheet, row: number, maxCol: number): void {
  const side: Partial<ExcelJS.Border> = { style: "thin", color: { argb: argb(HEADER_BORDER_COLOR) } };
  for (let c = 1; c <= maxCol; c++) {
    const cell = ws.getCell(row, c);
    restyle(cell, {
      font: { ...(cell.font ? clone(cell.font) : DEFAULT_FONT), bold: true },
      fill: solidFill(HEADER_COLOR),
      border: { left: { ...side }, right: { ...side }, top: { ...side }, bottom: { ...side } },
    });
  }
}

const GRID_COLOR = "BFBFBF"; // like Excel's own gridlines, but also shown on colored cells and in print
type Side = "left" | "right" | "top" | "bottom";
const SIDES: Side[] = ["left", "right", "top", "bottom"];

/** A thin border on every side of every cell in the block. Sides that already have a border keep it. */
export function outlineCells(ws: Worksheet, firstRow: number, lastRow: number, maxCol: number): void {
  for (let r = firstRow; r <= lastRow; r++) {
    for (let c = 1; c <= maxCol; c++) {
      const cell = ws.getCell(r, c);
      const b = (cell.border ?? {}) as Partial<ExcelJS.Borders>;
      if (SIDES.every((s) => b[s]?.style)) continue;
      const out: Partial<ExcelJS.Borders> = clone(b);
      for (const s of SIDES) {
        if (!b[s]?.style) out[s] = { style: "thin", color: { argb: argb(GRID_COLOR) } };
      }
      restyle(cell, { border: out as ExcelJS.Borders });
    }
  }
}

/** Show the sheet's gridlines (some exports turn them off). */
export function showGridLines(ws: Worksheet): void {
  const view = ws.views?.[0] ?? {};
  ws.views = [{ ...view, showGridLines: true } as ExcelJS.WorksheetView, ...(ws.views?.slice(1) ?? [])];
}

// --------------------------------------------------------------------------
// Column widths and row heights
// --------------------------------------------------------------------------
const COLUMN_PADDING = 2; // extra characters of room in each column
export const DEFAULT_WIDTH = 8.43; // Excel's standard column width
const EXCELJS_UNSET_WIDTH = 9;
const MAX_ROW_HEIGHT = 409; // Excel's limit, in points

/** Roughly how many characters wide a value shows in Excel. */
export function textWidth(v: CellValue): number {
  if (v === null) return 0;
  if (typeof v === "boolean") return 5;
  if (typeof v === "number") return Number.isInteger(v) ? String(v).length : v.toFixed(2).length;
  if (v instanceof Date) return 10;
  if (v.startsWith("=")) return 6; // a formula shows its (short) result, not its text
  return Math.max(...v.split("\n").map(charCount));
}

/** Size every column to its longest value, kept between minWidth and maxWidth. Hidden columns stay hidden. */
export function fitColumnWidths(ws: Worksheet, minWidth: number, maxWidth: number): void {
  const { rows, cols } = sheetSize(ws);
  const longest = new Array<number>(cols + 1).fill(0);
  for (let r = 1; r <= rows; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const v = cellValue(row.getCell(c));
      if (v !== null) longest[c] = Math.max(longest[c], textWidth(v));
    }
  }
  for (let c = 1; c <= cols; c++) {
    const width = Math.min(Math.max(longest[c] + COLUMN_PADDING, minWidth), maxWidth);
    // ExcelJS doesn't save a width of exactly 9 (it takes that for "not set"), which would
    // leave the column at Excel's narrower default; a hair more is saved and looks the same.
    ws.getColumn(c).width = width === EXCELJS_UNSET_WIDTH ? width + 1e-6 : width;
  }
}

/** How many lines `text` takes when Excel word-wraps it at about charsPerLine. */
export function wrappedLines(text: string, charsPerLine: number): number {
  const per = Math.max(1, charsPerLine);
  let lines = 0;
  for (const para of text.split("\n")) {
    let used = 0, count = 1;
    for (const word of para.split(/\s+/).filter(Boolean)) {
      const n = charCount(word);
      if (used && used + 1 + n > per) { count += 1; used = 0; }
      if (used) used += 1 + n;
      else { // a word longer than the line breaks across lines
        count += n ? Math.floor((n - 1) / per) : 0;
        used = n % per || Math.min(n, per);
      }
    }
    lines += count;
  }
  return lines;
}

/** Each row only as tall as its longest wrapped cell, at the current column widths.
 *  Hidden columns don't count; hidden rows stay hidden. */
export function fitRowHeights(ws: Worksheet): void {
  const { rows, cols } = sheetSize(ws);
  const widths: number[] = [], hidden = new Set<number>();
  for (let c = 1; c <= cols; c++) {
    const col = ws.getColumn(c);
    widths[c] = col.width || DEFAULT_WIDTH;
    if (col.hidden) hidden.add(c);
  }
  for (let r = 1; r <= rows; r++) {
    const row = ws.getRow(r);
    let height = 0;
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.getCell(c);
      const v = cellValue(cell);
      if (v === null || hidden.has(c)) continue;
      const size = cell.font?.size || 11;
      const text = valueText(v);
      let lines = 1;
      if (cell.alignment?.wrapText && !text.startsWith("=")) {
        // Column width ≈ characters of "0"; ordinary text fits ~10% more.
        lines = wrappedLines(text, Math.trunc((widths[c] * 1.1 * 11) / size) - 1);
      }
      height = Math.max(height, lines * (size * 15 / 11) + 2);
    }
    row.height = height ? Math.min(Math.max(height, 15), MAX_ROW_HEIGHT) : (undefined as unknown as number);
  }
}

// --------------------------------------------------------------------------
// Moving cells (for sorting)
// --------------------------------------------------------------------------
interface CellCopy { value: ExcelJS.CellValue; style: Partial<ExcelJS.Style>; note: unknown }

export function copyCell(cell: Cell): CellCopy {
  return {
    value: cell.type === ExcelJS.ValueType.Merge ? null : cell.value,
    style: clone(cell.style ?? {}),
    note: (cell as unknown as { _comment?: { note: unknown } })._comment?.note,
  };
}

export function pasteCell(cell: Cell, copy: CellCopy): void {
  cell.value = copy.value;
  cell.style = clone(copy.style);
  const raw = cell as unknown as { _comment?: unknown };
  if (copy.note !== undefined) cell.note = copy.note as string;
  else delete raw._comment;
}

/** Delete a column; the ones after it shift left. (ExcelJS leaves an emptied cell at
 *  the end of each row, which would still count as part of the sheet; it's dropped.) */
export function deleteColumn(ws: Worksheet, col: number): void {
  ws.spliceColumns(col, 1);
  ws.eachRow({ includeEmpty: true }, (row) => {
    const cells = (row as unknown as { _cells: unknown[] })._cells;
    if (cells.length >= col) cells.length -= 1;
  });
}

/** The sheet's merged ranges, keyed by their top-left cell. (ExcelJS keeps them in a private field.) */
function merges(ws: Worksheet): Record<string, { range: string }> {
  return (ws as unknown as { _merges?: Record<string, { range: string }> })._merges ?? {};
}

/** Every merged range, like "B2:D2". */
export function mergedRanges(ws: Worksheet): string[] {
  return Object.values(merges(ws)).map((m) => m.range);
}

/** Remove every merged range (moving cells would leave them covering the wrong cells). */
export function unmergeAll(ws: Worksheet): void {
  for (const m of Object.keys(merges(ws))) ws.unMergeCells(m);
}

/** A cell value's formula text, or null when it isn't a formula. */
export function formulaOf(v: ExcelJS.CellValue): string | null {
  return v && typeof v === "object" && "formula" in v && typeof v.formula === "string" ? v.formula : null;
}

/** Rewrite every formula in the sheet (e.g. to follow moved rows or columns). */
export function rewriteFormulas(ws: Worksheet, fix: (formula: string) => string): void {
  const { rows } = sheetSize(ws);
  for (let r = 1; r <= rows; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= row.cellCount; c++) {
      const cell = row.getCell(c);
      const f = formulaOf(cell.value);
      if (f !== null) cell.value = { formula: fix(f) } as ExcelJS.CellFormulaValue;
    }
  }
}
