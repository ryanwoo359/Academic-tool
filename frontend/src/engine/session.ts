// One uploaded Summatives file: its scores, the change history, and the data the grid draws.
//
// Everything is worked out here (scores, colors, counts, point biserials, final
// scores, pass / not passing); the grid only draws what state() returns and
// rearranges it (sorting, hiding columns, finding students). A change makes a new
// session, so the previous one is left as it was.

import { activeSheet, loadWorkbook, readValues } from "./excel";
import {
  canRedo, canUndo, edit, entryAction, setStatus, entryStatus, isAutomatic, redo,
  rowName, startHistory, timeText, undo, undoAll, type NameOf, type EntryKind, type HistoryEntry as Entry, type Versioned,
} from "./history";
import {
  analyze, BP_BAND, cellKey, parseCellKey, percents, totalCol, idColumn, withIdColumn, type IdColumn, columnOrder, counts, editTargets, essayTextCols, finalBand, firstCol, passNote, SORT_OPTIONS,
  studentName, TOTAL_KINDS, type Analysis, type EditMode, type Question, type Rank, type Score, type Sheet,
  type QuestionStatus, type SortKey, type TotalKind,
} from "./summatives";
import { type CellValue, dateText, display, roundTo } from "./values";

export type { QuestionStatus, Rank, Score, SortKey, TotalKind };
export type Value = string | number | null;

export interface Column {
  col: number; // 1-based column in the uploaded sheet
  header: Value;
  role: "pts" | "answer" | "feedback" | "total" | "other";
  q: number | null;
  essay: boolean;
  hideable: boolean;
  isId: boolean; // the ID column (1, 2, 3...) added before the first question
  essayText: boolean;
  status: QuestionStatus | null; // for a question's columns: counts, bonus or omitted
  total: TotalKind | null;
}

export interface Row {
  row: number; // sheet row
  key: boolean; // an "ANSWER KEY" row, not a student
  name: string;
  cells: Value[]; // by column: cells[col - 1]
  fills: (Score | null)[]; // each cell's color: 2 green, 1 yellow, 0 red
  final: number | null; // final score (students only)
  id: number | null; // the student's number in the ID column
}

export interface QuestionInfo {
  q: number;
  col: number; // its Pts column
  essay: boolean;
  scored: number; // students with a score
  counts: Record<Score, number>;
  percents: Record<Score, number> | null; // the same as whole percents adding up to 100 (null: no scores)
  pointBiserial: number | null;
  answers: [string, number][]; // answer and how many students gave it, most common first
  status: QuestionStatus;
}

export interface OverrideInfo {
  row: number;
  col: number;
  original: string; // as shown to people; "blank" for an empty cell
}

export interface HistoryChange { q: number; student: string; old: Score | null; new: Score | null } // null: blank

export interface HistoryEntry {
  number: number;
  time: string; // "2026-11-20 14:05:09", the computer's time
  at: number; // the same, in milliseconds (Date.getTime)
  action: string;
  subject: string; // what it did; for an undo / redo, what the entry it acts on did (action without "Undid #n: ")
  kind: EntryKind;
  target: number | null; // for undo / redo: the entry it acts on
  automatic: boolean;
  undone: boolean;
  undoneBy: number | null; // the undo that took this change back
  status: string;
  canUndo: boolean;
  canRedo: boolean;
  changeCount: number;
  changes: HistoryChange[];
}

export interface State {
  sourceName: string;
  columns: Column[];
  columnOrders: Record<SortKey, number[]>;
  sortOptions: Record<SortKey, string>;
  rows: Row[];
  questions: QuestionInfo[];
  overrides: OverrideInfo[];
  pass: {
    mark: number; // final score needed to pass
    bpUpTo: number; // final scores from the pass mark up to this are BP (yellow); above it FP
    questions: number; // questions that count toward the pass mark
    bonus: number[]; // bonus questions (by number)
    omitted: number[]; // omitted questions (by number)
    note: string; // the rule in words
  };
  fixes: string[]; // things filled in automatically while reading the file (e.g. a missing header)
  history: HistoryEntry[];
}

export type Change =
  | { mode: "cell"; q: number; row: number; score: Score | "original" }
  | { mode: "column"; q: number; score: Score | "original" }
  | { mode: "answer"; q: number; answer: string; score: Score | "original" }
  | { mode: "undo_all" }
  | { mode: "status"; q: number; status: QuestionStatus }
  | { mode: "undo_entry"; entry: number }
  | { mode: "redo_entry"; entry: number };

const MAX_LISTED_CHANGES = 100;

/** A value the grid can show: numbers stay numbers, everything else is text. */
function cellJson(v: CellValue): Value {
  if (v === null || typeof v === "number" || typeof v === "string") return v;
  if (v instanceof Date) return dateText(v);
  return v ? "True" : "False";
}

let uploads = 0;

export class SummativeSession implements Versioned {
  private constructor(
    readonly id: number, // which upload this is (stays the same as scores are changed)
    readonly sourceName: string,
    readonly source: Uint8Array, // the file as uploaded; downloads are made from it
    readonly idCol: IdColumn, // the ID column added to it
    readonly sheet: Sheet,
    readonly analysis: Analysis,
    readonly history: Entry[],
  ) {}

  /** Read an uploaded file. Throws with a message to show when it can't be used. */
  static async open(name: string, data: Uint8Array): Promise<SummativeSession> {
    const wb = await loadWorkbook(data);
    const { values, rows, cols } = readValues(activeSheet(wb));
    // An ID column (1, 2, 3... for the students) goes just before the first question; everything
    // from then on (scores, changes, the download) uses the sheet with it in.
    const uploaded: Sheet = { values, rows, cols };
    const idCol = idColumn(analyze(uploaded));
    const sheet = withIdColumn(uploaded, idCol);
    const analysis = analyze(sheet);
    return new SummativeSession(++uploads, name, data, idCol, sheet, analysis, startHistory(analysis));
  }

  private next(v: Versioned): SummativeSession {
    return new SummativeSession(this.id, this.sourceName, this.source, this.idCol, v.sheet, v.analysis, v.history);
  }

  /** Apply one change from the page. Throws with a message to show. */
  apply(change: Change): SummativeSession {
    if (change.mode === "undo_all") return this.next(undoAll(this));
    if (change.mode === "undo_entry" || change.mode === "redo_entry") {
      return this.next(change.mode === "undo_entry" ? undo(this, change.entry) : redo(this, change.entry));
    }
    const q = this.analysis.questions.get(change.q);
    if (!q) throw new Error("Pick a question.");
    if (change.mode === "status") return this.next(setStatus(this, q, change.status));
    const score = change.score === "original" ? null : change.score;
    const row = change.mode === "cell" ? change.row : null;
    const answer = change.mode === "answer" ? change.answer : null;
    const rows = editTargets(this.analysis, q, change.mode as EditMode, row, answer);
    if (!rows.length) throw new Error("No students matched that change.");
    return this.next(edit(this, q, rows, { mode: change.mode, q: q.num, score, answer, row }));
  }

  /** Who a student is in the history: their name, or just their row when student info is hidden. */
  nameOf(anonymous = false): NameOf {
    if (!anonymous) return (row) => studentName(this.analysis, row);
    return (row) => {
      const id = this.studentId(row);
      return id === null ? rowName(row) : `student ID ${id}`;
    };
  }

  /** For an undo / redo entry: the entry it acts on. */
  private targetOf(e: Entry): Entry | undefined {
    return (e.kind === "undo" || e.kind === "redo") && e.target !== null ? this.history[e.target - 1] : undefined;
  }

  /** A student's number in the ID column (null for rows that aren't students). */
  studentId(row: number): number | null {
    return this.idCol.ids.get(row) ?? null;
  }

  /** The grid's data. `anonymous` (student info hidden): the history says which row, not who. */
  state({ anonymous = false } = {}): State {
    const a = this.analysis;
    const nameOf = this.nameOf(anonymous);
    const owner = new Map<number, Question>();
    a.questions.forEach((q) => q.cols.forEach((c) => owner.set(c, q)));
    const totalKind = new Map(a.totalCols.map((c, i) => [c, TOTAL_KINDS[i]]));

    const columns: Column[] = [];
    for (let col = 1; col <= a.maxCol; col++) {
      const q = owner.get(col);
      let role: Column["role"] = "other";
      if (q) role = col === q.ptsCol ? "pts" : col === q.answerCol ? "answer" : "feedback";
      else if (totalKind.has(col)) role = "total";
      columns.push({
        col, header: cellJson(a.grid[a.headerRow - 1][col - 1]), role, q: q ? q.num : null, essay: !!q?.essay,
        hideable: a.hideCols.includes(col), isId: col === this.idCol.col, essayText: !!q && essayTextCols(q).includes(col), status: q && q.ptsCol !== null ? q.status : null,
        total: totalKind.get(col) ?? null,
      });
    }

    // the colors: scores, and the final score and Passed (FP / BP / NP) by band
    const ptsQ = new Map<number, number>();
    a.questions.forEach((q) => { if (q.ptsCol !== null) ptsQ.set(q.ptsCol, q.num); });
    const [finalCol, passedCol] = [totalCol(a, "final"), totalCol(a, "passed")];
    const rows: Row[] = [];
    for (let r = a.firstData; r <= a.lastData; r++) {
      const final = a.finals.get(r) ?? null;
      const fills: (Score | null)[] = [];
      for (let col = 1; col <= a.maxCol; col++) {
        let fill: Score | null = null;
        if (ptsQ.has(col)) fill = a.questions.get(ptsQ.get(col) as number)?.scores.get(r) ?? null;
        else if (final !== null && col === finalCol) fill = finalBand(final, a.passMark);
        else if (final !== null && col === passedCol) fill = finalBand(final, a.passMark); // FP / BP / NP, like the final score
        fills.push(fill);
      }
      rows.push({
        row: r, key: a.keyRows.includes(r), name: studentName(a, r), id: this.studentId(r),
        cells: a.grid[r - 1].slice(0, a.maxCol).map(cellJson), fills, final,
      });
    }

    const questions: QuestionInfo[] = [...a.questions.values()]
      .sort((x, y) => firstCol(x) - firstCol(y))
      .filter((q) => q.ptsCol !== null)
      .map((q) => {
        const tally = new Map<string, number>();
        q.answers.forEach((ans) => tally.set(ans, (tally.get(ans) ?? 0) + 1));
        const c = counts(q);
        return {
          q: q.num, col: q.ptsCol as number, essay: q.essay, scored: q.scores.size,
          counts: c,
          percents: percents(c),
          pointBiserial: q.pointBiserial,
          status: q.status,
          answers: [...tally].sort(([x, nx], [y, ny]) => ny - nx || (x < y ? -1 : x > y ? 1 : 0)),
        };
      });

    const columnOrders = Object.fromEntries((Object.keys(SORT_OPTIONS) as SortKey[])
      .map((s) => [s, columnOrder(a.questions, a.maxCol, s, a.emptyCols)])) as Record<SortKey, number[]>;

    return {
      sourceName: this.sourceName,
      columns,
      columnOrders,
      sortOptions: { ...SORT_OPTIONS },
      rows,
      questions,
      overrides: [...a.overrides.keys()]
        .map(parseCellKey)
        .sort(([r1, c1], [r2, c2]) => r1 - r2 || c1 - c2)
        .map(([row, col]) => ({ row, col, original: display(a.originals.get(cellKey(row, col)) ?? null) || "blank" })),
      pass: { mark: a.passMark, bpUpTo: roundTo(a.passMark + BP_BAND, 4), questions: a.questionCount, bonus: a.bonus, omitted: a.omitted,
        note: passNote(a) },
      fixes: a.inferred.map((i) => i.note),
      history: this.history.slice().reverse().map((e) => ({
        number: e.number,
        time: timeText(e.time),
        at: e.time.getTime(),
        action: entryAction(this.history, e, nameOf),
        subject: entryAction(this.history, this.targetOf(e) ?? e, nameOf),
        kind: e.kind,
        target: e.target,
        automatic: isAutomatic(e),
        undone: e.undoneBy !== null,
        undoneBy: e.undoneBy,
        status: entryStatus(e),
        canUndo: canUndo(e),
        canRedo: canRedo(e),
        changeCount: e.changes.length,
        changes: e.changes.slice(0, MAX_LISTED_CHANGES).map((c) => ({
          q: c.question, student: nameOf(c.row), old: c.old, new: c.new,
        })),
      })),
    };
  }
}

