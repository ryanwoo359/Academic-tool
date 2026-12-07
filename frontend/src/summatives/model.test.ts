// What the grid does with the engine's data: sort, filter, order and hide.
// The fixture is the engine's real output for a sample sheet (engine/state.test.ts keeps it current).
import { describe, expect, it } from "vitest";

import fixture from "./fixtures/sample-state.json";
import {
  editable, filterRows, formatValue, lastRedoable, lastUndoable, orderRows, visibleColumns,
  type HistoryEntry, type State,
} from "./model";

const state = fixture as unknown as State;
const ids = (rows: State["rows"]) => rows.map((r) => r.cells[0]);

describe("sorting students by final score", () => {
  it("keeps the answer key in place and ties in their original order", () => {
    expect(ids(orderRows(state.rows, "original"))).toEqual(["ANSWER KEY", 101, 102, 103, 104, 105, 106]);
    expect(ids(orderRows(state.rows, "desc"))).toEqual(["ANSWER KEY", 101, 104, 106, 102, 103, 105]);
    expect(ids(orderRows(state.rows, "asc"))).toEqual(["ANSWER KEY", 105, 103, 102, 106, 101, 104]);
  });

  it("doesn't change the rows it was given", () => {
    const before = ids(state.rows);
    orderRows(state.rows, "desc");
    expect(ids(state.rows)).toEqual(before);
  });
});

describe("finding students", () => {
  it("matches name, ID or other info columns", () => {
    expect(ids(filterRows(state.rows, state.columns, "diaz"))).toEqual([102]);
    expect(ids(filterRows(state.rows, state.columns, "Sam Lee"))).toEqual([101]);
    expect(ids(filterRows(state.rows, state.columns, "10"))).toEqual([101, 102, 103, 104, 105, 106]);
    expect(filterRows(state.rows, state.columns, "  ")).toBe(state.rows);
  });

  it("finds a student by their ID", () => {
    const id3 = state.rows.find((r) => r.id === 3)!;
    const found = filterRows(state.rows, state.columns, "3");
    expect(found[0]).toBe(id3); // the student with ID 3 comes first
    expect(found.filter((r) => r === id3)).toHaveLength(1); // listed once
    expect(filterRows(state.rows, state.columns, "ID 3")).toEqual([id3]);
    expect(filterRows(state.rows, state.columns, "id: 3")).toEqual([id3]);
    expect(filterRows(state.rows, state.columns, "#3")).toEqual([id3]);
    expect(filterRows(state.rows, state.columns, "ID 99")).toEqual([]);
  });

  it("only searches IDs while student info is hidden", () => {
    const id3 = state.rows.find((r) => r.id === 3)!;
    expect(filterRows(state.rows, state.columns, "diaz", true)).toEqual([]); // names can't be looked up
    expect(filterRows(state.rows, state.columns, "10", true)).toEqual([]); // nor StudentIDs
    expect(filterRows(state.rows, state.columns, "3", true)).toEqual([id3]);
    expect(filterRows(state.rows, state.columns, "#3", true)).toEqual([id3]);
  });

  it("ignores answers and scores", () => {
    expect(filterRows(state.rows, state.columns, "essay")).toEqual([]); // "essay" only appears in answer cells
  });
});

describe("columns", () => {
  const headers = (sort: "original" | "essay_first", info: boolean, essay: boolean) =>
    visibleColumns(state, sort, info, essay).map((c) => c.header);

  it("follow the engine's orders and hide student info / essay text", () => {
    expect(headers("original", false, false).slice(0, 6)).toEqual(["StudentID", "Last Name", "First Name", "ID", "Q1", "Q1 Pts"]);
    expect(headers("original", true, true).slice(0, 5)).toEqual(["ID", "Q1", "Q1 Pts", "Q2", "Q2 Pts"]); // the ID stays
    expect(headers("essay_first", false, true).slice(3, 7)).toEqual(["ID", "Q3 Pts", "Q1", "Q1 Pts"]);
    expect(headers("original", true, true).slice(-5)).toEqual(
      ["Total 2s (FP)", "Total 1s (BP)", "Total 0s (NP)", "Final Score", "Passed"]);
  });

  it("only scores of students can be changed by hand", () => {
    const pts = state.columns.find((c) => c.header === "Q1 Pts")!;
    const answer = state.columns.find((c) => c.header === "Q1")!;
    expect(editable(pts, state.rows[1])).toBe(true);
    expect(editable(pts, state.rows[0])).toBe(false); // answer key
    expect(editable(answer, state.rows[1])).toBe(false);
  });
});

it("shows numbers like the sheet", () => {
  expect([formatValue(17.5), formatValue(2), formatValue(null), formatValue("Yes"), formatValue(0.1 + 0.2)])
    .toEqual(["17.5", "2", "", "Yes", "0.3"]);
});

describe("undo / redo shortcuts", () => {
  const entry = (number: number, kind: HistoryEntry["kind"], extra: Partial<HistoryEntry> = {}): HistoryEntry => ({
    number, time: "", at: 0, action: "", subject: "", kind, target: null, automatic: kind === "auto", undone: false, undoneBy: null, status: "",
    canUndo: kind === "edit" || kind === "undo_all", canRedo: false, changeCount: 1, changes: [], ...extra,
  });

  it("undo takes the newest change; redo brings back the most recently undone one", () => {
    const history = [ // newest first
      entry(4, "undo", { target: 2 }),
      entry(3, "undo", { target: 1 }),
      entry(2, "edit", { canUndo: false, canRedo: true, undone: true }),
      entry(1, "edit", { canUndo: false, canRedo: true, undone: true }),
    ];
    expect(lastUndoable(history)).toBeUndefined();
    expect(lastRedoable(history)?.number).toBe(2);
    expect(lastUndoable([entry(2, "edit"), entry(1, "auto")])?.number).toBe(2);
  });
});
