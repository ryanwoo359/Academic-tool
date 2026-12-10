// Arranging the grid's data (engine/session.ts) for the screen.
//
// The engine does every calculation (scores, colors, counts, point biserials,
// final scores, pass / not passing). This file only arranges what it worked out:
// row and column order, hidden columns and finding students.

export type {
  Change, Column, HistoryChange, HistoryEntry, OverrideInfo as Override, QuestionInfo as Question, QuestionStatus, Rank, Row, Score,
  SortKey, State, Value,
} from "../engine/session";
import type { Column, HistoryEntry, QuestionInfo as Question, Rank, Row, Score, SortKey, State, Value } from "../engine/session";
import { SCORE_ORDER, SCORES as SCORE_INFO } from "../engine/summatives";

export { cellKey } from "../engine/summatives";
export { scoreLabel as scoreText } from "../engine/history"; // "2 (FP)", or "(blank)"

/** The scores in the order they're shown: 2, 1, 0. */
export const SCORES = SCORE_ORDER;
export const SCORE_LABEL = { 2: SCORE_INFO[2].label, 1: SCORE_INFO[1].label, 0: SCORE_INFO[0].label } as Record<Score, string>;

/** The questions in the order their columns are shown with this sort. */
export function questionsInViewOrder(state: State, sort: SortKey): Question[] {
  const pos = new Map(state.columnOrders[sort].map((col, i) => [col, i]));
  return [...state.questions].sort((a, b) => (pos.get(a.col) ?? 0) - (pos.get(b.col) ?? 0));
}

/** What each final score band means, in words. */
export const BAND_MEANING: Record<Score, string> = { 0: "No Pass", 1: "Borderline Passing", 2: "Full Pass" };

export interface Band { score: Score; label: string; relation: string; value: string }

/** The final score bands: NP < mark, BP = mark–bpUpTo, FP > bpUpTo. */
export function bands(pass: State["pass"]): Band[] {
  return [
    { score: 0, label: SCORE_LABEL[0], relation: "<", value: String(pass.mark) },
    { score: 1, label: SCORE_LABEL[1], relation: "=", value: `${pass.mark}–${pass.bpUpTo}` },
    { score: 2, label: SCORE_LABEL[2], relation: ">", value: String(pass.bpUpTo) },
  ];
}

/** The bands in one line: "NP < 7 · BP = 7–8 · FP > 8". */
export const bandsText = (pass: State["pass"]) => bands(pass).map((b) => `${b.label} ${b.relation} ${b.value}`).join(" · ");

/** How a value reads on screen: "17.5", "2", "" for empty. */
export function formatValue(v: Value): string {
  if (v === null) return "";
  if (typeof v === "number") return Number.isInteger(v) ? String(v) : String(Math.round(v * 100) / 100);
  return v;
}

/** Students with a final score swap places among themselves; other rows stay put. Ties keep their order. */
export function orderRows(rows: Row[], rank: Rank): Row[] {
  if (rank === "original") return rows;
  const slots: number[] = [];
  const ranked: Row[] = [];
  rows.forEach((r, i) => { if (r.final !== null) { slots.push(i); ranked.push(r); } });
  const final = (r: Row) => r.final as number;
  ranked.sort((a, b) => (rank === "asc" ? final(a) - final(b) : final(b) - final(a)));
  const out = rows.slice();
  slots.forEach((slot, i) => { out[slot] = ranked[i]; });
  return out;
}

/** "ID 3", "id: 3" or "#3": only the student with that ID. */
const ID_QUERY = /^(?:id\s*:?\s*|#\s*)(\d+)$/i;

/** Rows matching the search text.
 *  - a number ("3") finds the student with ID 3 first, then anyone whose name or info
 *    (StudentID, email...) contains it
 *  - "ID 3" / "#3" finds only the student with ID 3
 *  - while student info is hidden, only the ID is searched, so names can't be looked up */
export function filterRows(rows: Row[], columns: Column[], query: string, infoHidden = false): Row[] {
  const q = query.trim().toLowerCase();
  if (!q) return rows;
  const exact = q.match(ID_QUERY);
  const num = exact ? Number(exact[1]) : /^\d+$/.test(q) ? Number(q) : null;
  const byId = num === null ? [] : rows.filter((r) => r.id === num);
  if (exact || infoHidden) return byId;
  const cols = columns.filter((c) => c.role === "other" && !c.isId).map((c) => c.col); // IDs match exactly, above
  const others = rows.filter((r) => !byId.includes(r) && (r.name.toLowerCase().includes(q) ||
    cols.some((c) => formatValue(r.cells[c - 1]).toLowerCase().includes(q))));
  return [...byId, ...others];
}

export function visibleColumns(state: State, sort: SortKey, hideInfo: boolean, hideEssay: boolean): Column[] {
  const byCol = new Map(state.columns.map((c) => [c.col, c]));
  const order = state.columnOrders[sort] ?? state.columnOrders.original;
  return order
    .map((col) => byCol.get(col) as Column)
    .filter((c) => c && !(hideInfo && c.hideable) && !(hideEssay && c.essayText));
}

/** Can this cell's score be changed by hand? (A Pts column, not an answer-key row.) */
export function editable(col: Column, row: Row): boolean {
  return col.role === "pts" && !row.key;
}

/** The most recent change ⌘Z would undo (history is newest first). */
export function lastUndoable(history: HistoryEntry[]): HistoryEntry | undefined {
  return history.find((e) => e.canUndo);
}

/** The change undone most recently, for ⌘⇧Z: the newest "undo" whose target can still be redone. */
export function lastRedoable(history: HistoryEntry[]): HistoryEntry | undefined {
  for (const e of history) {
    if (e.kind !== "undo") continue;
    const target = history.find((x) => x.number === e.target);
    if (target?.canRedo) return target;
  }
  return undefined;
}
