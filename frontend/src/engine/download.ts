// The Summatives downloads: the analyzed sheet, and the change history as its own file.
//
// The analyzed sheet is made from the file as uploaded, so everything in it (other
// sheets, fonts, formats, formulas, notes) is kept, with the scores colored, changed
// scores noted, each student's totals added, and the count rows underneath.

import ExcelJS from "exceljs";

import {
  activeSheet, clone, copyCell, fitColumnWidths, fitRowHeights, formulaOf, loadWorkbook, mergedRanges, newWorkbook,
  outlineCells, outputFilename, pasteCell, restyle, rewriteFormulas, setBold, sheetSize, showGridLines, solidFill,
  styleHeaderRow, unmergeAll, unshareFormulas, workbookBytes, type Worksheet,
} from "./excel";
import { entryAction, entryQuestions, entryStatus, scoreLabel, timeText } from "./history";
import type { SummativeSession } from "./session";
import {
  BP_BAND, STATUS_SUFFIX, STATUS_SUFFIX_RE, columnOrder, counts, ID_HEADER, shiftFormulaColumns, type IdColumn, essayTextCols,
  parseCellKey, remapFormula, remapFormulaRows, rowOrder, SCORE_ORDER, SCORES, percents, PERCENT_ROW, POINT_BISERIAL_ROW,
  studentInfo, SUMMARY_LABELS, TOTAL_HEADERS, totalCol, validRank, validSort, type Analysis, type Rank,
  type Score, type SortKey,
} from "./summatives";
import { display } from "./values";

// Column widths (about one unit per character): wide enough for headers like
// "Q17 EssayGraderFeedback", counts and labels; long essays are capped.
export const MIN_COL_WIDTH = 6, MAX_COL_WIDTH = 50;

export interface DownloadOptions {
  sort?: SortKey;
  rank?: Rank;
  hideInfo?: boolean;
  hideEssay?: boolean;
}

export interface FileOut { name: string; data: Uint8Array }

/** Excel's classic band look (light fill, dark text of the same color) as a cell or rule style. */
function bandStyle(s: Score, forRule = false): Partial<ExcelJS.Style> {
  const { color, ink } = SCORES[s];
  // a conditional format's fill is its background color; a cell's is its foreground color
  const fill: ExcelJS.FillPattern = forRule
    ? { type: "pattern", pattern: "solid", bgColor: { argb: `FF${color}` } }
    : solidFill(color);
  return { fill, font: { color: { argb: `FF${ink}` } } };
}

/** A count cell under a Pts column: its band's fill (fixed: these aren't 2 / 1 / 0 values), with
 *  the sheet's usual black text (only the scores themselves get the colored text). */
function paintBand(cell: ExcelJS.Cell, s: Score): void {
  restyle(cell, { fill: bandStyle(s).fill });
}

/** The conditional formats this app writes, recognized by their formulas, so a file made by the
 *  app and opened again doesn't collect a second copy (or keep rules pointing at moved columns). */
const OUR_RULE = /^(AND\(ISNUMBER\([A-Z]+\d+\),|[A-Z]+\d+="(FP|BP|NP)"$)/;
const isOurs = (cf: ExcelJS.ConditionalFormattingOptions) =>
  cf.rules.length > 0 && cf.rules.every((r) => "formulae" in r && OUR_RULE.test(String(r.formulae?.[0] ?? "")));

/** Color the scores, final scores and Passed with Excel conditional formatting, so the colors
 *  follow when someone edits the file: a Pts cell by its value (2 / 1 / 0), the final score by
 *  its band around the pass mark, Passed by FP / BP / NP. One set of rules per run of student
 *  rows (answer key rows in between are left alone). `colOf` gives a column's place now. */
function addScoreRules(ws: Worksheet, a: Analysis, colOf: (src: number) => number): void {
  ws.removeConditionalFormatting((cf: ExcelJS.ConditionalFormattingOptions) => !isOurs(cf)); // keeps what the filter accepts
  const rows = [...a.finals.keys(), ...[...a.questions.values()].flatMap((q) => [...q.scores.keys()])];
  const runs: [number, number][] = [];
  for (const r of [...new Set(rows)].sort((x, y) => x - y)) {
    const last = runs[runs.length - 1];
    if (last && r === last[1] + 1) last[1] = r; else runs.push([r, r]);
  }
  const pass = a.passMark, top = a.passMark + BP_BAND;
  const add = (src: number, test: Record<Score, (cell: string) => string>) => {
    const letter = ws.getColumn(colOf(src)).letter;
    for (const [first, last] of runs) {
      const cell = `${letter}${first}`;
      ws.addConditionalFormatting({
        ref: `${cell}:${letter}${last}`,
        rules: SCORE_ORDER.map((s, i) => ({ type: "expression", priority: i + 1, formulae: [test[s](cell)], style: bandStyle(s, true) })),
      });
    }
  };
  const isNum = (cell: string, check: string) => `AND(ISNUMBER(${cell}),${check})`;
  const perScore = (test: (s: Score, cell: string) => string) =>
    Object.fromEntries(SCORE_ORDER.map((s) => [s, (cell: string) => test(s, cell)])) as Record<Score, (cell: string) => string>;
  const inBand: Record<Score, (c: string) => string> = {
    2: (c) => isNum(c, `${c}>${top}`), 1: (c) => isNum(c, `${c}>=${pass},${c}<=${top}`), 0: (c) => isNum(c, `${c}<${pass}`),
  };
  a.questions.forEach((q) => { if (q.ptsCol !== null) add(q.ptsCol, perScore((s, c) => isNum(c, `${c}=${s}`))); });
  add(totalCol(a, "final"), inBand);
  add(totalCol(a, "passed"), perScore((s, c) => `${c}="${SCORES[s].label}"`));
}

/** Put what analyze() worked out into the uploaded sheet. */
function writeAnalysis(ws: Worksheet, a: Analysis): void {
  for (const fix of a.inferred) ws.getCell(a.headerRow, fix.col).value = fix.name;

  // a bonus / omitted question's Pts header says so ("Q3 Pts (Bonus)", "Q3 Pts (Omitted)"), so the
  // file shows it and the app recognizes it when the file is opened again
  a.questions.forEach((q) => {
    if (q.ptsCol === null || q.status === q.statusInFile) return;
    const cell = ws.getCell(a.headerRow, q.ptsCol);
    const name = String(a.grid[a.headerRow - 1][q.ptsCol - 1] ?? `Q${q.num} Pts`).replace(STATUS_SUFFIX_RE, "");
    cell.value = name + STATUS_SUFFIX[q.status];
  });

  // scores changed by hand, each with a note giving the original
  a.overrides.forEach((score, key) => {
    const cell = ws.getCell(...parseCellKey(key));
    cell.value = score;
    cell.note = `Score changed by hand. Original: ${display(a.originals.get(key) ?? null) || "(blank)"}`;
  });

  // the scores, final scores and Passed are colored by conditional formatting (addScoreRules),
  // once the columns and rows are in their final places

  // each student's totals, final score and its band (Passed: FP / BP / NP)
  TOTAL_HEADERS.forEach((name, i) => {
    const cell = ws.getCell(a.headerRow, a.totalCols[i]);
    cell.value = name;
    setBold(cell);
  });
  for (const row of a.finals.keys()) {
    a.totalCols.forEach((col) => { ws.getCell(row, col).value = a.grid[row - 1][col - 1] as ExcelJS.CellValue; });
  }

  // under every Pts column: the number of 2s / 1s / 0s, the same as percentages, then the point biserial
  if (a.labelCol) {
    SUMMARY_LABELS.forEach((label, i) => {
      const cell = ws.getCell(a.summaryStart + i, a.labelCol as number);
      cell.value = label;
      setBold(cell);
    });
  }
  const pbRow = a.summaryStart + POINT_BISERIAL_ROW;
  a.questions.forEach((q) => {
    if (q.ptsCol === null) return;
    const c = counts(q);
    SCORE_ORDER.forEach((s, i) => {
      const cell = ws.getCell(a.summaryStart + i, q.ptsCol as number);
      cell.value = c[s];
      paintBand(cell, s);
      setBold(cell);
    });
    const p = percents(c);
    SCORE_ORDER.forEach((s, i) => {
      const cell = ws.getCell(a.summaryStart + PERCENT_ROW + i, q.ptsCol as number);
      cell.value = p ? p[s] / 100 : null; // a real percentage (0.8 shown as 80%)
      paintBand(cell, s);
      restyle(cell, { numFmt: "0%" });
      setBold(cell);
    });
    const cell = ws.getCell(pbRow, q.ptsCol);
    cell.value = q.pointBiserial === null ? "N/A" : q.pointBiserial;
    restyle(cell, { numFmt: "0.00" });
    setBold(cell);
  });
}

/** Put the columns in a new order (order[i] = source column of column i + 1). Styles,
 *  notes and hidden columns move with them, and formulas follow the moved columns. */
function reorderColumns(ws: Worksheet, order: number[]): void {
  unmergeAll(ws);
  const { rows } = sheetSize(ws);
  const newColOf = new Map(order.map((src, i) => [src, i + 1]));
  const hidden = order.map((src) => ws.getColumn(src).hidden);
  for (let r = 1; r <= rows; r++) {
    const copies = order.map((src) => copyCell(ws.getCell(r, src)));
    copies.forEach((copy, i) => {
      const f = formulaOf(copy.value);
      if (f !== null) copy.value = { formula: remapFormula(f, newColOf) } as ExcelJS.CellFormulaValue;
      pasteCell(ws.getCell(r, i + 1), copy);
    });
  }
  hidden.forEach((h, i) => { ws.getColumn(i + 1).hidden = h; });
}

/** Move whole rows (values, styles, notes, hidden) to their new positions (dest -> source). */
function reorderRows(ws: Worksheet, order: Map<number, number>): void {
  const moves = [...order].filter(([dest, src]) => dest !== src);
  if (!moves.length) return;
  unmergeAll(ws);
  const { cols } = sheetSize(ws);
  const newRowOf = new Map([...order].map(([dest, src]) => [src, dest]));
  const snapshot = new Map<number, { cells: ReturnType<typeof copyCell>[]; hidden: boolean }>();
  for (const [, src] of moves) {
    const cells = Array.from({ length: cols }, (_, i) => copyCell(ws.getCell(src, i + 1)));
    snapshot.set(src, { cells, hidden: ws.getRow(src).hidden });
  }
  for (const [dest, src] of moves) {
    const { cells, hidden } = snapshot.get(src) as { cells: ReturnType<typeof copyCell>[]; hidden: boolean };
    cells.forEach((copy, i) => pasteCell(ws.getCell(dest, i + 1), copy));
    ws.getRow(dest).hidden = hidden;
  }
  // formulas anywhere follow the moved rows
  rewriteFormulas(ws, (f) => remapFormulaRows(f, newRowOf));
}

/** Put the ID column into the uploaded sheet: the header takes its style from the column it
 *  pushes right; formulas and merged cells move over with their columns. */
function insertIdColumn(ws: Worksheet, id: IdColumn): void {
  const { rows } = sheetSize(ws);
  const merges = mergedRanges(ws);
  unmergeAll(ws);
  rewriteFormulas(ws, (f) => shiftFormulaColumns(f, id.col));
  const column = Array.from({ length: Math.max(rows, 1) }, (_, i) => (i === 0 ? ID_HEADER : id.ids.get(i + 1) ?? null));
  ws.spliceColumns(id.col, 0, column);
  const header = ws.getCell(1, id.col);
  const next = ws.getCell(1, id.col + 1);
  if (next.style && Object.keys(next.style).length) header.style = clone(next.style);
  for (const range of merges) ws.mergeCells(shiftFormulaColumns(range, id.col));
}

/** The analyzed sheet as a workbook, sorted and with columns hidden as chosen. */
export async function buildWorkbook(session: SummativeSession, opts: DownloadOptions = {}) {
  const a = session.analysis;
  const wb = await loadWorkbook(session.source);
  const ws = activeSheet(wb);
  unshareFormulas(ws);
  insertIdColumn(ws, session.idCol);
  writeAnalysis(ws, a);

  const maxCol = Math.max(sheetSize(ws).cols, a.maxCol);
  const order = columnOrder(a.questions, maxCol, validSort(opts.sort), a.emptyCols);
  if (order.some((src, i) => src !== i + 1)) reorderColumns(ws, order);
  reorderRows(ws, rowOrder(a.finals, validRank(opts.rank)));
  const newCol = new Map(order.map((src, i) => [src, i + 1]));
  addScoreRules(ws, a, (src) => newCol.get(src) ?? src);

  // Outline every cell: the students (with the header) and the count rows below them.
  // Excel hides its gridlines on colored cells and doesn't print them, so borders are used.
  showGridLines(ws);
  const lastCol = sheetSize(ws).cols;
  outlineCells(ws, a.headerRow, a.lastData, lastCol);
  outlineCells(ws, a.summaryStart, a.summaryStart + POINT_BISERIAL_ROW, lastCol);
  fitColumnWidths(ws, MIN_COL_WIDTH, MAX_COL_WIDTH);
  const hidden = new Set([
    ...(opts.hideInfo ? a.hideCols : []),
    ...(opts.hideEssay ? [...a.questions.values()].flatMap(essayTextCols) : []),
  ]);
  order.forEach((src, i) => { if (hidden.has(src)) ws.getColumn(i + 1).hidden = true; });
  fitRowHeights(ws);
  return { wb, ws, order };
}

export async function buildDownload(session: SummativeSession, opts: DownloadOptions = {}): Promise<FileOut> {
  const { wb } = await buildWorkbook(session, opts);
  return { name: outputFilename(session.sourceName, "_analyzed"), data: await workbookBytes(wb) };
}

// --------------------------------------------------------------------------
// The downloadable history file
// --------------------------------------------------------------------------
function addHeader(ws: Worksheet, names: string[]): number {
  const row = ws.addRow(names).number;
  styleHeaderRow(ws, row, sheetSize(ws).cols);
  return row;
}

/** The change history as its own file. With `anonymous` (student info hidden) students are
 *  given by their row only: no names or IDs. */
export async function historyDownload(session: SummativeSession, { anonymous = false } = {}): Promise<FileOut> {
  const a = session.analysis;
  const nameOf = session.nameOf(anonymous);
  const action = (e: (typeof session.history)[number]) => entryAction(session.history, e, nameOf);
  const wb = newWorkbook();
  const blank = (s: string) => s || null;

  const summary = wb.addWorksheet("Summary");
  summary.addRow(["Change history for", session.sourceName]);
  summary.addRow(["Downloaded", timeText(new Date())]);
  summary.addRow(["Scores changed by hand (now)", a.overrides.size]);
  for (let r = 1; r <= 3; r++) setBold(summary.getCell(r, 1));
  summary.addRow([]);
  const headerRow = addHeader(summary, ["#", "Time", "Change", "Questions", "Scores changed", "Status"]);
  for (const e of session.history) {
    summary.addRow([e.number, timeText(e.time), action(e), blank(entryQuestions(e)), e.changes.length, blank(entryStatus(e))]);
  }
  if (!session.history.length) summary.addRow([null, null, "No changes were made."]);
  summary.views = [{ state: "frozen", ySplit: headerRow, xSplit: 0, topLeftCell: `A${headerRow + 1}` }];
  fitColumnWidths(summary, 6, 80);

  const details = wb.addWorksheet("Details");
  const who = anonymous ? [] : ["StudentID", "Last Name", "First Name"];
  addHeader(details, ["#", "Time", "Change", "Question", "Sheet row", ...who, "Old score", "New score"]);
  for (const e of session.history) {
    for (const c of e.changes) {
      const info = anonymous ? [] : studentInfo(a, c.row).map(blank);
      details.addRow([e.number, timeText(e.time), action(e), `Q${c.question}`, c.row, ...info, scoreLabel(c.old), scoreLabel(c.new)]);
    }
  }
  details.views = [{ state: "frozen", ySplit: 1, xSplit: 0, topLeftCell: "A2" }];
  fitColumnWidths(details, 6, 60);
  return { name: outputFilename(session.sourceName, "_change_history"), data: await workbookBytes(wb) };
}

