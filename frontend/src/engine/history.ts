// Change history for the Summatives tool.
//
// Every change to the scores (one student, a whole question, everyone with a
// given answer, back to original, undo all) is added to the history, along with
// automatic fixes made when the file was read (e.g. a missing "Q17 Pts" header).
// The scores are always worked out by replaying the history over the uploaded
// file, so any single change can be undone (or redone) on its own.

import { analyze, cellKey, parseCellKey, type QuestionStatus, type Analysis, type Override, type Question, type Score, SCORES, type Sheet } from "./summatives";
import { toScore } from "./values";

export interface ScoreChange {
  question: number;
  row: number; // row in the uploaded sheet
  old: Score | null;
  new: Score | null;
}

/** How an entry affects the scores when the history is replayed:
 *    "edit"     effects = cellKey -> score, null meaning "back to the original"
 *    "undo_all" every hand change before it is dropped
 *    "undo" / "redo"  turn entry `target` off / on again
 *    "auto"     a fix made while reading the file (logged only) */
export type EntryKind = "edit" | "undo_all" | "undo" | "redo" | "auto" | "status";

/** What a hand change did, so its description can name the student or not (see entryAction). */
export interface EditInfo {
  mode: string; // "cell" | "column" | "answer"
  q: number;
  score: Score | null;
  answer: string | null;
  row: number | null; // the student's sheet row, for one cell
}

export interface HistoryEntry {
  number: number;
  time: Date;
  action: string; // for "auto" and "undo_all"; edits and undo / redo are described by entryAction()
  edit?: EditInfo;
  status?: { q: number; to: QuestionStatus }; // "status": question q made a bonus, omitted, or counted again
  changes: ScoreChange[];
  kind: EntryKind;
  effects: Map<string, Score | null>;
  target: number | null;
  undoneBy: number | null; // the entry that undid this one
}

const pad = (n: number) => String(n).padStart(2, "0");

/** "2026-11-20 14:05:09" in the computer's time zone. */
export function timeText(d: Date): string {
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

export const isAutomatic = (e: HistoryEntry) => e.kind === "auto";
const UNDOABLE: EntryKind[] = ["edit", "undo_all", "status"];
export const canUndo = (e: HistoryEntry) => UNDOABLE.includes(e.kind) && e.undoneBy === null;
export const canRedo = (e: HistoryEntry) => UNDOABLE.includes(e.kind) && e.undoneBy !== null;
export const entryStatus = (e: HistoryEntry) => (e.undoneBy ? `Undone by #${e.undoneBy}` : "");
export const entryQuestions = (e: HistoryEntry) => {
  const nums = new Set(e.changes.map((c) => c.question));
  if (e.status) nums.add(e.status.q);
  return [...nums].sort((a, b) => a - b).map((n) => `Q${n}`).join(", ");
};

export function scoreLabel(score: Score | null): string {
  if (score === null) return "(blank)";
  return `${score} (${SCORES[score].label})`;
}

/** Plain-language description of a change, e.g. 'Set Q3 to 2 (FP) for everyone'. */
export function describeEdit(mode: string, qnum: number, score: Score | null, answer?: string | null, student = ""): string {
  const to = score === null ? "back to the original score" : `to ${scoreLabel(score)}`;
  const verb = score === null ? "Reset" : "Set";
  const who: Record<string, string> = {
    cell: student ? `for ${student}` : "for one student",
    column: "for everyone",
    answer: `for students who answered "${answer ?? ""}"`,
  };
  return `${verb} Q${qnum} ${to} ${who[mode] ?? ""}`.trim();
}

/** Who a student is in descriptions: their name and ID, or (with student info hidden) their row. */
export type NameOf = (row: number) => string;
export const rowName: NameOf = (row) => `the student in row ${row}`;

/** An entry in words, e.g. 'Set Q3 to 2 (FP) for Sam Lee (101)' or 'Undid #2: ...'. */
export function entryAction(entries: HistoryEntry[], e: HistoryEntry, nameOf: NameOf): string {
  if ((e.kind === "undo" || e.kind === "redo") && e.target !== null) {
    const target = entries[e.target - 1];
    return `${e.kind === "undo" ? "Undid" : "Redid"} #${e.target}: ${target ? entryAction(entries, target, nameOf) : ""}`;
  }
  if (e.kind === "status" && e.status) {
    const { q, to } = e.status;
    return to === "bonus" ? `Made Q${q} a bonus question` : to === "omit" ? `Omitted Q${q}` : `Counted Q${q} again`;
  }
  if (e.kind === "edit" && e.edit) {
    const x = e.edit;
    return describeEdit(x.mode, x.q, x.score, x.answer, x.mode === "cell" && x.row ? nameOf(x.row) : "");
  }
  return e.action;
}

/** Every score that differs between two versions of the same file. */
export function diffScores(before: Analysis, after: Analysis): ScoreChange[] {
  const changes: ScoreChange[] = [];
  for (const num of [...after.questions.keys()].sort((a, b) => a - b)) {
    const was = before.questions.get(num)?.scores ?? new Map<number, Score>();
    const now = (after.questions.get(num) as Question).scores;
    const rows = [...new Set([...was.keys(), ...now.keys()])].sort((a, b) => a - b);
    for (const row of rows) {
      const o = was.get(row) ?? null, n = now.get(row) ?? null;
      if (o !== n) changes.push({ question: num, row, old: o, new: n });
    }
  }
  return changes;
}

/** A new upload's history: the automatic fixes made while reading the file. */
export function startHistory(a: Analysis): HistoryEntry[] {
  return a.inferred.map((fix, i) => ({
    number: i + 1, time: new Date(), action: `Automatic: ${fix.note}`, changes: [], kind: "auto",
    effects: new Map(), target: null, undoneBy: null,
  }));
}

/** The score a cell had in the uploaded file. */
function originalScore(a: Analysis, key: string): Score | null {
  if (a.originals.has(key)) return toScore(a.originals.get(key) ?? null);
  const [row, col] = parseCellKey(key);
  for (const q of a.questions.values()) if (q.ptsCol === col) return q.scores.get(row) ?? null;
  return null;
}

/** Hand changes that result from applying every entry that isn't undone, in order. */
function replay(a: Analysis, entries: HistoryEntry[]): { overrides: Map<string, Score>; statuses: Map<number, QuestionStatus> } {
  let overrides = new Map<string, Score>();
  // bonus / omitted questions start as the file marked them
  const statuses = new Map([...a.questions.values()].map((q) => [q.num, q.statusInFile]));
  for (const e of entries) {
    if (e.undoneBy !== null) continue;
    if (e.kind === "status" && e.status) statuses.set(e.status.q, e.status.to);
    else if (e.kind === "undo_all") overrides = new Map();
    else if (e.kind === "edit") {
      e.effects.forEach((score, key) => {
        if (score === null || score === originalScore(a, key)) overrides.delete(key);
        else overrides.set(key, score);
      });
    }
  }
  return { overrides, statuses };
}

export function overrideList(overrides: Map<string, Score>): Override[] {
  return [...overrides].map(([key, score]) => {
    const [row, col] = parseCellKey(key);
    return { row, col, score };
  });
}

export interface Versioned { sheet: Sheet; analysis: Analysis; history: HistoryEntry[] }

/** A new history entry: its kind, and what it needs.
 *    edit      effects (cellKey -> score, null = back to the original) and the edit described
 *    undo/redo target, the entry it acts on
 *    status    the question and what it now counts as
 *    undo_all  action, its description */
export interface NewEntry {
  kind: EntryKind;
  action?: string;
  effects?: Map<string, Score | null>;
  target?: number;
  edit?: EditInfo;
  status?: { q: number; to: QuestionStatus };
}

/** Add an entry to the history and return the file re-scored to match.
 *  Throws when the entry wouldn't change any score. */
export function applyChange(v: Versioned, change: NewEntry): Versioned {
  const { kind, target = null } = change;
  const entries = v.history.map((e) => ({ ...e })); // copies: the old version stays as it was
  const entry: HistoryEntry = {
    number: entries.length + 1, time: new Date(), action: change.action ?? "", edit: change.edit, status: change.status,
    changes: [], kind, effects: new Map(change.effects), target, undoneBy: null,
  };
  if (kind === "undo" || kind === "redo") {
    if (target === null || !(target >= 1 && target <= entries.length)) throw new Error("That change isn't in the history.");
    const undone = entries[target - 1];
    if (kind === "undo" && !canUndo(undone)) throw new Error(`#${target} can't be undone.`);
    if (kind === "redo" && !canRedo(undone)) throw new Error(`#${target} isn't undone.`);
    undone.undoneBy = kind === "undo" ? entry.number : null;
  }

  const replayed = replay(v.analysis, [...entries, entry]);
  const analysis = analyze(v.sheet, overrideList(replayed.overrides), replayed.statuses);
  entry.changes = diffScores(v.analysis, analysis);
  const statusChanged = analysis.bonus.join() !== v.analysis.bonus.join() || analysis.omitted.join() !== v.analysis.omitted.join();
  if (!entry.changes.length && !statusChanged) {
    if (kind === "undo" || kind === "redo") {
      const verb = kind === "undo" ? "Undoing" : "Redoing";
      throw new Error(`${verb} #${target} wouldn't change any scores — later changes already replaced them.`);
    }
    throw new Error("Nothing changed — those students already had that score.");
  }
  return { sheet: v.sheet, analysis, history: [...entries, entry] };
}

/** Set (or reset, when score is null) one question's score for some students. */
export function edit(v: Versioned, q: Question, rows: number[], info: EditInfo): Versioned {
  if (q.ptsCol === null) throw new Error(`Q${q.num} has no Pts column.`);
  if (info.score !== null && !(info.score in SCORES)) throw new Error("Score must be 2, 1 or 0.");
  const effects = new Map(rows.map((r) => [cellKey(r, q.ptsCol as number), info.score]));
  return applyChange(v, { kind: "edit", effects, edit: info });
}

const STATUS_NAME: Record<QuestionStatus, string> = { count: "counted", bonus: "a bonus question", omit: "omitted" };

/** Count a question as usual, make it a bonus question, or omit it. */
export function setStatus(v: Versioned, q: Question, to: QuestionStatus): Versioned {
  if (q.ptsCol === null) throw new Error(`Q${q.num} has no Pts column.`);
  if (q.status === to) throw new Error(`Q${q.num} is already ${STATUS_NAME[to]}.`);
  if (q.status === "count" && v.analysis.questionCount <= 1) {
    throw new Error("At least one question has to count toward the pass mark.");
  }
  return applyChange(v, { kind: "status", status: { q: q.num, to } });
}

export function undoAll(v: Versioned): Versioned {
  if (!v.analysis.overrides.size) throw new Error("There are no changes to undo.");
  return applyChange(v, { kind: "undo_all", action: "Undid all score changes (back to the uploaded scores)" });
}

export function undo(v: Versioned, n: number): Versioned {
  return applyChange(v, { kind: "undo", target: n });
}

export function redo(v: Versioned, n: number): Versioned {
  return applyChange(v, { kind: "redo", target: n });
}
