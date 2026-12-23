// Summatives: color-code scores, count them, total each student, and sort questions.
//
// Column naming conventions (header row = row 1):
//   "Q13"                     the student's answer
//   "Q13 Pts"                 the score: 2 = FP, 1 = BP, 0 = NP
//   "Q13 EssayGraderFeedback" grader feedback (essay questions)
//
// A question is an essay when the first filled-in cell under any of its
// columns says "N/A - Essay"; every other question is multiple choice.
//
// analyze() works on the sheet's values only and is quick, so it runs again after
// every change to the scores. The downloaded file is made from the original file
// by download.ts, using what analyze() worked out.

import {
  type CellValue, columnIndex, columnLetter, display, isBlank, isEmpty, normalizeHeader, roundTo, toScore,
  valueText,
} from "./values";

export type Score = 0 | 1 | 2;

// "Q13 Pts", or "Q13 Pts (Bonus)" / "Q13 Pts (Omitted)" as the app writes them in downloads
const PTS_HEADER = /^\s*Q\s*(\d+)\s*Pts\s*(?:\(\s*(bonus|omitted|omit)\s*\))?\s*$/i;
export const STATUS_SUFFIX_RE = /\s*\(\s*(bonus|omitted|omit)\s*\)\s*$/i;

/** How a question counts:
 *    count  as usual: toward the pass mark and the final score
 *    bonus  its points count in the final score, but it isn't counted toward the pass mark
 *    omit   left out: not in the final score, the totals or the pass mark */
export type QuestionStatus = "count" | "bonus" | "omit";
export const STATUS_SUFFIX: Record<QuestionStatus, string> = { count: "", bonus: " (Bonus)", omit: " (Omitted)" };
const ANSWER_HEADER = /^\s*Q\s*(\d+)\s*$/i;
const FEEDBACK_HEADER = /^\s*Q\s*(\d+)\s*Essay\s*Grader\s*Feedback\s*$/i;
const ANSWER_KEY = /answer\s*key/i;
const ESSAY_MARKER = /^\s*n\s*\/?\s*a\s*[-–—:]?\s*essay\s*$/i;
/** "N/A - Essay": the marker under an essay question's columns (the row under the header), not an answer. */
export const isEssayMarker = (text: string) => ESSAY_MARKER.test(text);

/** Student-info columns that can be hidden (compared with normalizeHeader). */
const HIDEABLE_COLUMNS = new Set(["studentid", "lastname", "firstname", "email"]);
/** Columns that name a student in the change history, in this order. */
const STUDENT_COLUMNS = ["studentid", "lastname", "firstname"];

/** score -> label, and Excel's classic conditional-formatting look: "Green Fill with Dark Green
 *  Text", "Yellow Fill with Dark Yellow Text", "Light Red Fill with Dark Red Text". */
export const SCORES: Record<Score, { label: string; color: string; ink: string }> = {
  2: { label: "FP", color: "C6EFCE", ink: "006100" },
  1: { label: "BP", color: "FFEB9C", ink: "9C5700" },
  0: { label: "NP", color: "FFC7CE", ink: "9C0006" },
};
export const SCORE_ORDER: Score[] = [2, 1, 0];

export const SORT_OPTIONS = {
  original: "Original order",
  number: "Question number",
  mc_first: "Multiple choice first",
  essay_first: "Essay first",
} as const;
export type SortKey = keyof typeof SORT_OPTIONS;

/** Order of the student rows, by Final Score (ties keep their original order). */
export const RANK_OPTIONS = {
  original: "Original order",
  asc: "Final score: least to greatest",
  desc: "Final score: greatest to least",
} as const;
export type Rank = keyof typeof RANK_OPTIONS;

export const POINT_BISERIAL_LABEL = "Point biserial";
// Under every Pts column: the number of 2s / 1s / 0s, the same as percentages, then the point biserial
export const SUMMARY_LABELS = [
  ...SCORE_ORDER.map((s) => `# of ${s}s (${SCORES[s].label})`),
  ...SCORE_ORDER.map((s) => `% ${SCORES[s].label}`),
  POINT_BISERIAL_LABEL,
];
export const PERCENT_ROW = SCORE_ORDER.length; // first percentage row (after the counts)
export const POINT_BISERIAL_ROW = 2 * SCORE_ORDER.length; // after the counts and percentages

// Per-student totals added after the last column. Final score = FPs + half of BPs;
// a student passes with at least PASS_FRACTION of the number of scored questions.
export const BP_WEIGHT = 0.5;
export const PASS_FRACTION = 0.7;
export const BP_BAND = 1; // a final score from the pass mark up to pass mark + this is BP; above it is FP
export const TOTAL_HEADERS = ["Total 2s (FP)", "Total 1s (BP)", "Total 0s (NP)", "Final Score", "Passed"];
export type TotalKind = "fp" | "bp" | "np" | "final" | "passed";
export const TOTAL_KINDS: TotalKind[] = ["fp", "bp", "np", "final", "passed"];

export interface Question {
  num: number;
  cols: number[]; // every column for this question
  ptsCol: number | null;
  answerCol: number | null;
  essay: boolean;
  answers: Map<number, string>; // sheet row -> answer text (students only)
  scores: Map<number, Score>; // sheet row -> score
  pointBiserial: number | null;
  statusInFile: QuestionStatus; // what its Pts header says ("(Bonus)", "(Omitted)" or nothing)
  status: QuestionStatus;
}

export const cellKey = (row: number, col: number) => `${row}:${col}`;

/** cellKey back to its [row, col]. */
export const parseCellKey = (key: string): [number, number] => {
  const [row, col] = key.split(":").map(Number);
  return [row, col];
};

/** The uploaded sheet's values. values[row - 1][col - 1]. */
export interface Sheet {
  values: CellValue[][];
  rows: number;
  cols: number;
}

export interface Analysis {
  questions: Map<number, Question>; // in column order
  grid: CellValue[][]; // the sheet as analyzed: headers filled in, changed scores, totals (rows 1..lastData)
  maxCol: number; // columns in the analyzed sheet (with the totals)
  headerRow: number;
  firstData: number;
  lastData: number;
  summaryStart: number; // first of the count rows
  labelCol: number | null; // where the count rows' labels go
  hideCols: number[]; // student-info columns
  emptyCols: number[]; // no header and no data
  keyRows: number[]; // "ANSWER KEY" rows (not students)
  inferred: { col: number; name: string; note: string }[]; // headers that were missing and filled in
  students: Map<number, [string, string, string]>; // row -> (id, last, first)
  overrides: Map<string, Score>; // cellKey -> score changed by hand
  originals: Map<string, CellValue>; // cellKey -> its value in the uploaded file
  totalCols: number[];
  questionCount: number; // questions with a Pts column that count toward the pass mark
  bonus: number[]; // bonus questions (by number)
  omitted: number[]; // omitted questions (by number)
  passMark: number; // final score needed to pass
  finals: Map<number, number>; // student row -> final score
}

export interface Override { row: number; col: number; score: Score }

const fmt = (n: number) => String(roundTo(n, 4));

/** The final score needed to pass: PASS_FRACTION of the questions that count, rounded to the
 *  nearest 0.5 (12.6 -> 12.5, 16.8 -> 17), so the NP / BP / FP limits are whole or half points,
 *  like the final scores themselves. */
export function passMarkFor(questionCount: number): number {
  return Math.round(roundTo(PASS_FRACTION * questionCount, 4) * 2) / 2;
}

export function passNote(a: Analysis): string {
  const list = (nums: number[]) => nums.map((n) => `Q${n}`).join(", ");
  const parts: string[] = [];
  if (a.bonus.length === 1) parts.push(`${list(a.bonus)} is a bonus question: its points count, but it isn't one of the ${a.questionCount}`);
  if (a.bonus.length > 1) parts.push(`${list(a.bonus)} are bonus questions: their points count, but they aren't among the ${a.questionCount}`);
  if (a.omitted.length === 1) parts.push(`${list(a.omitted)} is omitted: it doesn't count at all`);
  if (a.omitted.length > 1) parts.push(`${list(a.omitted)} are omitted: they don't count at all`);
  const bonusNote = parts.length ? ` (${parts.join("; ")})` : "";
  const exact = roundTo(PASS_FRACTION * a.questionCount, 4);
  const rounded = exact === a.passMark ? "" : ` (${fmt(exact)}, rounded to the nearest 0.5)`;
  return `Final Score = number of 2s (FP) + ${BP_WEIGHT} × number of 1s (BP). ` +
    `Passing is ${Math.round(PASS_FRACTION * 100)}% of ${a.questionCount} questions${bonusNote}${rounded}: ` +
    `${fmt(a.passMark)} or higher. Final scores below ${fmt(a.passMark)} are NP (red), ` +
    `${fmt(a.passMark)} to ${fmt(a.passMark + BP_BAND)} are BP (yellow), ` +
    `above ${fmt(a.passMark + BP_BAND)} are FP (green).`;
}

/** How many students got each score. */
export function counts(q: Question): Record<Score, number> {
  const out: Record<Score, number> = { 2: 0, 1: 0, 0: 0 };
  q.scores.forEach((s) => { out[s] += 1; });
  return out;
}

/** Each score's share of a question's scores, in whole percents that always add up to 100
 *  (largest remainder: the points left after rounding down go to the biggest fractions).
 *  null when nobody has a score. */
export function percents(c: Record<Score, number>): Record<Score, number> | null {
  const total = c[2] + c[1] + c[0];
  if (!total) return null;
  const exact = SCORE_ORDER.map((s) => ({ s, v: (c[s] * 100) / total }));
  const out = { 2: 0, 1: 0, 0: 0 } as Record<Score, number>;
  exact.forEach(({ s, v }) => { out[s] = Math.floor(v); });
  let left = 100 - SCORE_ORDER.reduce((sum: number, s) => sum + out[s], 0);
  for (const { s } of [...exact].sort((a, b) => (b.v % 1) - (a.v % 1) || b.v - a.v)) {
    if (left <= 0) break;
    out[s] += 1;
    left -= 1;
  }
  return out;
}

export const firstCol = (q: Question) => Math.min(...q.cols);

/** For an essay: its answer and grader-feedback columns (everything but Pts). */
export const essayTextCols = (q: Question) => (q.essay ? q.cols.filter((c) => c !== q.ptsCol) : []);

/** Pearson correlation, or null when there are too few students or no spread. */
export function correlation(xs: number[], ys: number[]): number | null {
  const n = xs.length;
  if (n < 2) return null;
  const mx = xs.reduce((a, b) => a + b, 0) / n, my = ys.reduce((a, b) => a + b, 0) / n;
  let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < n; i++) {
    sxy += (xs[i] - mx) * (ys[i] - my);
    sxx += (xs[i] - mx) ** 2;
    syy += (ys[i] - my) ** 2;
  }
  if (sxx === 0 || syy === 0) return null;
  return sxy / Math.sqrt(sxx * syy);
}

/** Correlate each question's score with the student's total of all Pts columns.
 *  Only students with a score on that question are included. The total is the sum
 *  of every 0/1/2 score the student has (the question itself included), leaving out
 *  omitted questions. */
function pointBiserials(questions: Map<number, Question>): void {
  const totals = new Map<number, number>();
  questions.forEach((q) => {
    if (q.status !== "omit") q.scores.forEach((s, row) => totals.set(row, (totals.get(row) ?? 0) + s));
  });
  questions.forEach((q) => {
    const rows = [...q.scores.keys()].sort((a, b) => a - b);
    const r = correlation(rows.map((row) => q.scores.get(row) as number), rows.map((row) => totals.get(row) as number));
    q.pointBiserial = r === null ? null : roundTo(r, 2);
  });
}

/** Group each question's columns ("Q13", "Q13 Pts", feedback) together. */
function findQuestions(headers: CellValue[]): Map<number, Question> {
  const questions = new Map<number, Question>();
  headers.forEach((value, i) => {
    if (value === null) return;
    const name = valueText(value);
    const pts = PTS_HEADER.exec(name);
    const answer = pts ? null : ANSWER_HEADER.exec(name);
    const m = pts ?? answer ?? FEEDBACK_HEADER.exec(name);
    if (!m) return;
    const num = Number(m[1]);
    let q = questions.get(num);
    if (!q) {
      q = {
        num, cols: [], ptsCol: null, answerCol: null, essay: false, answers: new Map(), scores: new Map(), pointBiserial: null,
        statusInFile: "count", status: "count",
      };
      questions.set(num, q);
    }
    const col = i + 1;
    q.cols.push(col);
    if (pts) {
      q.ptsCol = col;
      const mark = pts[2]?.toLowerCase(); // "(Bonus)" / "(Omitted)" after "Pts"
      q.statusInFile = mark === "bonus" ? "bonus" : mark ? "omit" : "count";
    }
    else if (answer) q.answerCol = col;
  });
  return questions;
}

/** Last row with any value in it (formatted-but-empty rows don't count). */
function lastDataRow(sheet: Sheet): number {
  for (let r = sheet.rows; r > 0; r--) {
    if (sheet.values[r - 1].some((v) => !isEmpty(v))) return r;
  }
  return 0;
}

export function finalBand(final: number, passMark: number): Score {
  if (final < passMark) return 0;
  return final <= passMark + BP_BAND ? 1 : 2;
}

export function finalScore(c: Record<Score, number>): number {
  return c[2] + BP_WEIGHT * c[1];
}

/** The column of one of the totals ("final", "passed"...). */
export const totalCol = (a: Analysis, kind: TotalKind): number => a.totalCols[TOTAL_KINDS.indexOf(kind)];

// --------------------------------------------------------------------------
// analyze(), step by step
// --------------------------------------------------------------------------
const range = (a: number, b: number) => Array.from({ length: Math.max(0, b - a + 1) }, (_, i) => a + i);

/** A copy of the sheet's values that analyze() fills in (headers, changed scores, totals).
 *  It can grow: a missing Pts header can be found just past the last column. */
class WorkGrid {
  readonly values: CellValue[][];
  maxCol: number;

  constructor(sheet: Sheet) {
    this.values = sheet.values.map((row) => row.slice());
    this.maxCol = sheet.cols;
  }

  get(r: number, c: number): CellValue {
    return this.values[r - 1]?.[c - 1] ?? null;
  }

  set(r: number, c: number, v: CellValue): void {
    while (this.values.length < r) this.values.push([]);
    this.values[r - 1][c - 1] = v;
    this.widen(c);
  }

  widen(col: number): void {
    this.maxCol = Math.max(this.maxCol, col);
  }

  /** Every row padded to maxCol. */
  padded(): CellValue[][] {
    for (const row of this.values) while (row.length < this.maxCol) row.push(null);
    return this.values;
  }
}

/** A column with no header, right after a question's answer column, that holds only
 *  0/1/2 scores is that question's Pts column (its header was lost): label it. */
function inferPtsHeaders(g: WorkGrid, headerRow: number, headers: CellValue[], questions: Map<number, Question>,
  dataRows: number[]): Analysis["inferred"] {
  const inferred: Analysis["inferred"] = [];
  questions.forEach((q) => {
    const col = (q.answerCol ?? 0) + 1;
    if (q.ptsCol !== null || q.answerCol === null || !isBlank(headers[col - 1] ?? null)) return;
    g.widen(col);
    // ignore formulas (e.g. a COUNTIF someone added under the scores)
    const filled = dataRows.map((r) => g.get(r, col)).filter((v) => !isBlank(v) && !valueText(v).startsWith("="));
    if (filled.length && filled.every((v) => toScore(v) !== null)) {
      const name = `Q${q.num} Pts`;
      g.set(headerRow, col, name);
      headers[col - 1] = name;
      q.cols = [...q.cols, col].sort((a, b) => a - b);
      q.ptsCol = col;
      inferred.push({ col, name, note: `Column ${columnLetter(col)} had no header but holds Q${q.num} scores, so it was labeled "${name}".` });
    }
  });
  return inferred;
}

/** Rows that say "ANSWER KEY" in a column that isn't a question's. */
function findKeyRows(g: WorkGrid, questionCols: Set<number>, dataRows: number[]): number[] {
  return dataRows.filter((r) => range(1, g.maxCol).some((c) => {
    const v = g.get(r, c);
    return !questionCols.has(c) && ANSWER_KEY.test(v ? valueText(v) : "");
  }));
}

/** Put the scores changed by hand into the grid, remembering what each cell held. */
function applyOverrides(g: WorkGrid, overrideList: Override[]): { overrides: Map<string, Score>; originals: Map<string, CellValue> } {
  const overrides = new Map<string, Score>(), originals = new Map<string, CellValue>();
  for (const o of overrideList) {
    const key = cellKey(o.row, o.col);
    overrides.set(key, o.score);
    originals.set(key, g.get(o.row, o.col));
    g.set(o.row, o.col, o.score);
  }
  return { overrides, originals };
}

/** Each question's kind (essay or multiple choice), students' answers, and scores. */
function readQuestions(g: WorkGrid, questions: Map<number, Question>, dataRows: number[], students: number[]): void {
  questions.forEach((q) => {
    q.essay = q.cols.some((c) => {
      const first = dataRows.map((r) => g.get(r, c)).find((v) => !isEmpty(v)) ?? null;
      return ESSAY_MARKER.test(first ? valueText(first) : "");
    });
    if (q.answerCol !== null && !q.essay) {
      for (const r of students) {
        const answer = display(g.get(r, q.answerCol));
        if (answer) q.answers.set(r, answer);
      }
    }
    if (q.ptsCol === null) return;
    for (const r of dataRows) { // answer-key rows too
      const s = toScore(g.get(r, q.ptsCol));
      if (s !== null) q.scores.set(r, s);
    }
  });
}

/** Each student's totals, final score and pass, in new columns after the last used one. */
function addTotals(g: WorkGrid, headerRow: number, headers: CellValue[], questions: Map<number, Question>,
  students: number[], passMark: number): { totalCols: number[]; finals: Map<number, number> } {
  let lastUsed = 0;
  for (let c = 1; c <= g.maxCol; c++) {
    if (!isBlank(headers[c - 1] ?? null) || range(headerRow + 1, g.values.length).some((r) => !isBlank(g.get(r, c)))) lastUsed = c;
  }
  const totalCols = TOTAL_HEADERS.map((_, i) => lastUsed + 1 + i);
  TOTAL_HEADERS.forEach((name, i) => g.set(headerRow, totalCols[i], name));
  const finals = new Map<number, number>();
  for (const r of students) {
    const tally: Record<Score, number> = { 2: 0, 1: 0, 0: 0 };
    let any = false;
    questions.forEach((q) => {
      const s = q.status === "omit" ? undefined : q.scores.get(r); // omitted questions don't count
      if (s !== undefined) { tally[s] += 1; any = true; }
    });
    if (!any) continue;
    const final = finalScore(tally);
    finals.set(r, final);
    [tally[2], tally[1], tally[0], final, SCORES[finalBand(final, passMark)].label].forEach((v, i) => g.set(r, totalCols[i], v));
  }
  return { totalCols, finals };
}

/** Each student's (StudentID, Last Name, First Name), for the change history. */
function readStudentInfo(g: WorkGrid, headers: CellValue[], students: number[]): Map<number, [string, string, string]> {
  const found = new Map<string, number>();
  headers.forEach((h, i) => { if (h !== null) found.set(normalizeHeader(h), i + 1); });
  const infoCols = STUDENT_COLUMNS.map((k) => found.get(k));
  const info = new Map<number, [string, string, string]>();
  for (const r of students) {
    const who = infoCols.map((c) => (c ? display(g.get(r, c)) : "")) as [string, string, string];
    if (who.some(Boolean)) info.set(r, who);
  }
  return info;
}

const questionNums = (questions: Map<number, Question>, status: QuestionStatus) =>
  [...questions.values()].filter((q) => q.status === status).map((q) => q.num).sort((x, y) => x - y);

/** Score, colors, counts and totals for a sheet, with some scores changed by hand. */
export function analyze(sheet: Sheet, overrideList: Override[] = [], statuses?: Map<number, QuestionStatus>): Analysis {
  const headerRow = 1;
  const g = new WorkGrid(sheet);
  const headers = Array.from({ length: sheet.cols }, (_, i) => g.get(headerRow, i + 1));
  const questions = findQuestions(headers);
  const firstData = headerRow + 1, lastData = lastDataRow(sheet);
  const dataRows = range(firstData, lastData);

  const inferred = inferPtsHeaders(g, headerRow, headers, questions, dataRows);
  if (![...questions.values()].some((q) => q.ptsCol !== null)) {
    throw new Error('No columns named like "Q13 Pts" were found in the header row.');
  }

  const questionCols = new Set([...questions.values()].flatMap((q) => q.cols));
  const emptyColsBefore = range(1, g.maxCol).filter((c) => isBlank(headers[c - 1] ?? null) && dataRows.every((r) => isBlank(g.get(r, c))));
  const keyRows = findKeyRows(g, questionCols, dataRows);
  const { overrides, originals } = applyOverrides(g, overrideList);
  const isKey = new Set(keyRows);
  const students = dataRows.filter((r) => !isKey.has(r));
  readQuestions(g, questions, dataRows, students);

  // bonus / omitted questions: as set in the app, or else as the file's headers say
  questions.forEach((q) => {
    q.status = q.ptsCol === null ? "count" : statuses ? statuses.get(q.num) ?? "count" : q.statusInFile;
  });
  pointBiserials(questions);
  const questionCount = [...questions.values()].filter((q) => q.ptsCol !== null && q.status === "count").length;
  const passMark = passMarkFor(questionCount);
  const { totalCols, finals } = addTotals(g, headerRow, headers, questions, students, passMark);

  const hideCols = range(1, headers.length).filter((c) => headers[c - 1] !== null && HIDEABLE_COLUMNS.has(normalizeHeader(headers[c - 1])));
  // count-row labels: the first non-question column, preferring one that isn't hideable so they stay visible
  const free = range(1, sheet.cols).filter((c) => !questionCols.has(c));
  const labelCol = free.find((c) => !hideCols.includes(c)) ?? free[0] ?? null;

  return {
    questions, grid: g.padded(), maxCol: g.maxCol, headerRow, firstData, lastData,
    summaryStart: lastData + 2, // one blank spacer row first
    labelCol, hideCols,
    emptyCols: emptyColsBefore.filter((c) => !totalCols.includes(c)),
    keyRows, inferred, students: readStudentInfo(g, headers, students), overrides, originals, totalCols, questionCount, passMark, finals,
    bonus: questionNums(questions, "bonus"),
    omitted: questionNums(questions, "omit"),
  };
}

// --------------------------------------------------------------------------
// Who a change to the scores applies to
// --------------------------------------------------------------------------
export type EditMode = "cell" | "column" | "answer";

/** Sheet rows a change applies to.
 *  cell:   just that student's row
 *  column: every student who has a score for the question
 *  answer: every student whose answer (the "Q#" column) matches exactly */
export function editTargets(a: Analysis, q: Question, mode: EditMode, row?: number | null, answer?: string | null): number[] {
  if (mode === "cell") {
    const ok = row != null && a.firstData <= row && row <= a.lastData && !a.keyRows.includes(row);
    return ok ? [row as number] : [];
  }
  if (mode === "column") return [...q.scores.keys()].sort((x, y) => x - y);
  if (mode === "answer") {
    const want = (answer ?? "").trim();
    return [...q.answers].filter(([, a2]) => a2 === want).map(([r]) => r).sort((x, y) => x - y);
  }
  throw new Error(`Unknown change: ${mode as string}`);
}

export function studentInfo(a: Analysis, row: number): [string, string, string] {
  return a.students.get(row) ?? ["", "", ""];
}

export function studentName(a: Analysis, row: number): string {
  const [sid, last, first] = studentInfo(a, row);
  const name = [first, last].filter(Boolean).join(" ");
  return name && sid ? `${name} (${sid})` : name || sid || `row ${row}`;
}

// --------------------------------------------------------------------------
// Sorting questions (columns) and students (rows)
// --------------------------------------------------------------------------
type SortTuple = (number | boolean)[];
const SORT_KEYS: Record<SortKey, (q: Question) => SortTuple> = {
  original: (q) => [firstCol(q)],
  number: (q) => [q.num],
  mc_first: (q) => [q.essay, q.num],
  essay_first: (q) => [!q.essay, q.num],
};

function compareTuples(a: SortTuple, b: SortTuple): number {
  for (let i = 0; i < a.length; i++) {
    const x = Number(a[i]), y = Number(b[i]);
    if (x !== y) return x - y;
  }
  return 0;
}

export function validSort(sort: string | null | undefined): SortKey {
  return sort && sort in SORT_OPTIONS ? (sort as SortKey) : "original";
}

export function validRank(rank: string | null | undefined): Rank {
  return rank && rank in RANK_OPTIONS ? (rank as Rank) : "original";
}

/** Runs of side-by-side question columns. Completely empty columns don't break a run;
 *  any other column (a total, student info...) ends it. */
function questionBlocks(questions: Map<number, Question>, maxCol: number, emptyCols: number[]): number[][] {
  const questionCols = new Set([...questions.values()].flatMap((q) => q.cols));
  const joinable = new Set([...questionCols, ...emptyCols]);
  const blocks: number[][] = [];
  for (let col = 1; col <= maxCol; col++) {
    if (!joinable.has(col)) continue;
    const last = blocks[blocks.length - 1];
    if (last && last[last.length - 1] === col - 1) last.push(col);
    else blocks.push([col]);
  }
  // a run made only of empty columns isn't a block of questions
  return blocks.filter((b) => b.some((c) => questionCols.has(c)));
}

/** Entry i is the source column for destination column i + 1.
 *
 *  Questions are only reordered inside their own block of side-by-side question
 *  columns. Non-question columns never move, and a question never jumps past one,
 *  so sheets with totals between groups of questions (and formulas like
 *  COUNTIF(H3:AR3, 2) over a block) stay intact. Completely empty columns inside a
 *  block move to the end of the block. A question split across blocks stays put. */
export function columnOrder(questions: Map<number, Question>, maxCol: number, sort: SortKey, emptyCols: number[]): number[] {
  const order = Array.from({ length: maxCol }, (_, i) => i + 1);
  sort = validSort(sort);
  if (sort === "original") return order;
  const key = SORT_KEYS[sort];
  const owner = new Map<number, Question>();
  questions.forEach((q) => q.cols.forEach((c) => owner.set(c, q)));
  for (const block of questionBlocks(questions, maxCol, emptyCols)) {
    const inside = new Set(block);
    const movable: Question[] = [];
    for (const col of block) {
      const q = owner.get(col);
      if (q && !movable.includes(q) && q.cols.every((c) => inside.has(c))) movable.push(q);
    }
    const empties = block.filter((c) => !owner.has(c));
    const slots = block.filter((c) => !owner.has(c) || movable.includes(owner.get(c) as Question));
    const sorted = movable.slice().sort((a, b) => compareTuples(key(a), key(b)));
    const newCols = [...sorted.flatMap((q) => q.cols.slice().sort((a, b) => a - b)), ...empties];
    slots.forEach((slot, i) => { order[slot - 1] = newCols[i]; });
  }
  return order;
}

/** Destination row -> source row. Students with a final score swap places among
 *  themselves; every other row (answer keys, notes) stays put. */
export function rowOrder(finals: Map<number, number>, rank: Rank): Map<number, number> {
  rank = validRank(rank);
  const slots = [...finals.keys()].sort((a, b) => a - b);
  if (rank === "original") return new Map(slots.map((r) => [r, r]));
  const f = (r: number) => finals.get(r) as number;
  const ranked = slots.slice().sort((a, b) => (rank === "desc" ? f(b) - f(a) : f(a) - f(b))); // stable
  return new Map(slots.map((r, i) => [r, ranked[i]]));
}

// A1-style reference or range on this sheet: A1, $A$1, A1:B9 (not Sheet2!A1, not inside "text").
// Group 1 is the character before the reference (lookbehind isn't available in older Safari).
const CELL_REF = /"[^"]*"|(^|[^A-Za-z0-9_!.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![A-Za-z0-9_(!])/g;

type RefParts = [string, string, string, string, string, string | undefined, string | undefined, string | undefined, string | undefined];

function replaceRefs(formula: string, fix: (p: RefParts) => string | null): string {
  return formula.replace(CELL_REF, (whole: string, before?: string, ...rest: (string | undefined)[]) => {
    if (before === undefined) return whole; // a "quoted string"
    const out = fix([before, ...rest.slice(0, 8)] as RefParts);
    return out === null ? whole : before + out;
  });
}

/** Point a formula's references at the columns' new positions after a reorder.
 *  Single cells and single-column ranges (e.g. COUNTIF(AQ3:AQ127, 1)) follow their
 *  column. Ranges over several columns are left alone: questions only move within
 *  their block, so a range over a whole block still covers the same questions. */
export function remapFormula(formula: string, newColOf: Map<number, number>): string {
  const move = (letters: string) => {
    const c = columnIndex(letters);
    return columnLetter(newColOf.get(c) ?? c);
  };
  return replaceRefs(formula, ([, d1, c1, d2, r1, d3, c2, d4, r2]) => {
    if (c2 === undefined) return `${d1}${move(c1)}${d2}${r1}`;
    if (columnIndex(c1) !== columnIndex(c2)) return null;
    const n = move(c1);
    return `${d1}${n}${d2}${r1}:${d3}${n}${d4}${r2}`;
  });
}

/** Point a formula's references at the rows' new positions after a row sort.
 *  Ranges that span several rows (e.g. a whole column) are left alone. */
export function remapFormulaRows(formula: string, newRowOf: Map<number, number>): string {
  return replaceRefs(formula, ([, d1, c1, d2, r1, d3, c2, d4, r2]) => {
    const row = Number(r1);
    const n = newRowOf.get(row) ?? row;
    if (c2 === undefined) return `${d1}${c1}${d2}${n}`;
    if (Number(r2) !== row) return null;
    return `${d1}${c1}${d2}${n}:${d3}${c2}${d4}${n}`;
  });
}

// --------------------------------------------------------------------------
// The ID column: each student numbered 1, 2, 3... from the top, just before the first question
// --------------------------------------------------------------------------
export const ID_HEADER = "ID";

export interface IdColumn {
  col: number; // where it goes (the columns from here on move one to the right)
  ids: Map<number, number>; // sheet row -> the student's ID
}

/** Where the ID column goes and each student's ID. Students are the rows with at least
 *  one score that aren't answer-key rows (so the "N/A - Essay" marker row gets no ID). */
export function idColumn(a: Analysis): IdColumn {
  const col = Math.min(...[...a.questions.values()].map(firstCol));
  const rows = [...a.finals.keys()].sort((x, y) => x - y);
  return { col, ids: new Map(rows.map((r, i) => [r, i + 1])) };
}

/** Column references in a formula, after a column is inserted at `at`: columns from `at`
 *  on move one to the right (both ends of a range, so SUM(B2:F2) becomes SUM(B2:G2)). */
export function shiftFormulaColumns(formula: string, at: number): string {
  const move = (letters: string) => {
    const c = columnIndex(letters);
    return columnLetter(c >= at ? c + 1 : c);
  };
  const cells = replaceRefs(formula, ([, d1, c1, d2, r1, d3, c2, d4, r2]) =>
    c2 === undefined ? `${d1}${move(c1)}${d2}${r1}` : `${d1}${move(c1)}${d2}${r1}:${d3}${move(c2)}${d4}${r2}`);
  // whole columns, like SUM(D:D)
  return cells.replace(WHOLE_COLUMNS, (whole: string, before?: string, d1?: string, c1?: string, d2?: string, c2?: string) =>
    before === undefined ? whole : `${before}${d1}${move(c1 as string)}:${d2}${move(c2 as string)}`);
}

const WHOLE_COLUMNS = /"[^"]*"|(^|[^A-Za-z0-9_!.$:])(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})(?![A-Za-z0-9_(!:])/g;

/** The sheet with the ID column put in: header "ID", each student's ID, and formulas moved over. */
export function withIdColumn(sheet: Sheet, id: IdColumn): Sheet {
  const values = sheet.values.map((row, i) => {
    const out = row.map((v) => (typeof v === "string" && v.startsWith("=") ? shiftFormulaColumns(v, id.col) : v));
    out.splice(id.col - 1, 0, i === 0 ? ID_HEADER : id.ids.get(i + 1) ?? null);
    return out;
  });
  return { values, rows: sheet.rows, cols: sheet.cols + 1 };
}
