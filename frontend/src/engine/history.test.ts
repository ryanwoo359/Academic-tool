// The change history: every change is logged, any change can be undone or redone on
// its own, and the history downloads as its own Excel file.
import { describe, expect, it } from "vitest";

import { buildDownload, historyDownload } from "./download";
import { SummativeSession, type Change } from "./session";
import { allValues, makeXlsx, readXlsx, type RowValues, value } from "./testing";
import { loadWorkbook, cellValue } from "./excel";
import type { CellValue } from "./values";

const ROWS: RowValues[] = [["StudentID", "Last Name", "First Name", "Q1", "Q1 Pts", "Q2", "Q2 Pts"],
  [101, "Lee", "Sam", "A", 0, "B", 1],
  [102, "Diaz", "Ana", "B", 0, "B", 2],
  [103, "Kim", "Jo", "B", 2, "C", 0]];

const start = async (rows = ROWS) => SummativeSession.open("quiz.xlsx", await makeXlsx(rows));

/** Apply changes in order; ones that are refused are skipped (like the grid, which shows a message). */
function apply(s: SummativeSession, ...changes: Change[]): SummativeSession {
  for (const c of changes) {
    try { s = s.apply(c); } catch { /* refused */ }
  }
  return s;
}

async function historySheets(s: SummativeSession): Promise<[CellValue[][], CellValue[][]]> {
  const file = await historyDownload(s);
  expect(file.name).toBe("quiz_change_history.xlsx");
  const wb = await loadWorkbook(file.data);
  const rows = (name: string) => {
    const ws = wb.getWorksheet(name)!;
    const out: CellValue[][] = [];
    ws.eachRow({ includeEmpty: true }, (row, n) => {
      out[n - 1] = Array.from({ length: row.cellCount }, (_, i) => cellValue(row.getCell(i + 1)));
    });
    return Array.from(out, (r) => r ?? []);
  };
  return [rows("Summary"), rows("Details")];
}

/** Q1 Pts and Q2 Pts of the three students, as downloaded. */
async function scores(s: SummativeSession) {
  const ws = await readXlsx((await buildDownload(s)).data);
  return [2, 3, 4].map((r) => [value(ws, r, 6), value(ws, r, 8)]); // after the ID column (4)
}

const numbered = (rows: CellValue[][]) => rows.filter((r) => typeof r[0] === "number");

describe("the change history", () => {
  it("logs every change, and downloads it", async () => {
    const s = apply(await start(),
      { mode: "answer", q: 1, answer: "B", score: 2 },
      { mode: "cell", q: 2, row: 2, score: 2 },
      { mode: "cell", q: 2, row: 2, score: "original" },
      { mode: "undo_all" });

    const entries = s.state().history; // newest first
    expect(entries.map((e) => e.number)).toEqual([4, 3, 2, 1]);
    expect(entries[3].action).toBe('Set Q1 to 2 (FP) for students who answered "B"');
    expect(entries[2].changes).toEqual([{ q: 2, student: "Sam Lee (101)", old: 1, new: 2 }]);

    const [summary, details] = await historySheets(s);
    const header = summary.findIndex((r) => r[0] === "#");
    expect(summary[header]).toEqual(["#", "Time", "Change", "Questions", "Scores changed", "Status"]);
    const logged = summary.slice(header + 1);
    expect(logged.map((e) => e[0])).toEqual([1, 2, 3, 4]);
    expect(logged[0].slice(2, 5)).toEqual(['Set Q1 to 2 (FP) for students who answered "B"', "Q1", 1]); // 103 already had 2
    expect(logged[1][2]).toBe("Set Q2 to 2 (FP) for Sam Lee (101)");
    expect(logged[2][2]).toBe("Reset Q2 back to the original score for Sam Lee (101)");
    expect(logged[3].slice(2, 5)).toEqual(["Undid all score changes (back to the uploaded scores)", "Q1", 1]);
    expect(summary[0]).toEqual(["Change history for", "quiz.xlsx"]);

    expect(details[0]).toEqual(["#", "Time", "Change", "Question", "Sheet row", "StudentID", "Last Name",
      "First Name", "Old score", "New score"]);
    expect(details[1][0]).toBe(1);
    expect(details[1].slice(3)).toEqual(["Q1", 3, "102", "Diaz", "Ana", "0 (NP)", "2 (FP)"]);
    expect(details[2].slice(3)).toEqual(["Q2", 2, "101", "Lee", "Sam", "1 (BP)", "2 (FP)"]);
  });

  it("doesn't log changes that change nothing", async () => {
    const s = await start();
    expect(() => s.apply({ mode: "cell", q: 1, row: 4, score: 2 })).toThrow("Nothing changed"); // already 2
    expect(() => s.apply({ mode: "undo_all" })).toThrow("no changes");
    const [summary, details] = await historySheets(s);
    expect(summary[summary.length - 1].slice(0, 3)).toEqual([null, null, "No changes were made."]);
    expect(details).toHaveLength(1); // header only
  });

  it("logs automatic fixes, and keeps the history with the scores", async () => {
    const s = apply(await start([["StudentID", "Q1", null], [1, "A", 2], [2, "B", 0]]), // Q1's Pts header is missing
      { mode: "column", q: 1, score: 2 });
    const [summary] = await historySheets(s);
    const changes = numbered(summary).map((r) => r[2] as string);
    expect(changes[0]).toMatch(/^Automatic: Column D had no header/); // C before the ID column went in
    expect(changes[1]).toBe("Set Q1 to 2 (FP) for everyone");
    const ws = await readXlsx((await buildDownload(s)).data);
    expect([value(ws, 2, 4), value(ws, 3, 4)]).toEqual([2, 2]);
  });

  it("undoes any change and keeps later ones", async () => {
    let s = apply(await start(),
      { mode: "column", q: 1, score: 2 }, // 1
      { mode: "cell", q: 2, row: 4, score: 1 }); // 2
    expect(await scores(s)).toEqual([[2, 1], [2, 2], [2, 1]]);

    s = s.apply({ mode: "undo_entry", entry: 1 }); // 3: undo #1 only
    expect(await scores(s)).toEqual([[0, 1], [0, 2], [2, 1]]); // Q1 back, Q2 change kept

    const byNumber = new Map(s.state().history.map((e) => [e.number, e]));
    expect(byNumber.get(1)!.status).toBe("Undone by #3");
    expect(byNumber.get(1)!.canRedo).toBe(true);
    expect(byNumber.get(3)!.action).toBe("Undid #1: Set Q1 to 2 (FP) for everyone");
    expect([byNumber.get(3)!.kind, byNumber.get(3)!.target]).toEqual(["undo", 1]);
    expect(byNumber.get(1)!.undoneBy).toBe(3);
    expect(byNumber.get(3)!.subject).toBe("Set Q1 to 2 (FP) for everyone"); // what #1 did, without "Undid #1: "
    expect(byNumber.get(1)!.subject).toBe(byNumber.get(1)!.action);

    s = s.apply({ mode: "redo_entry", entry: 1 }); // 4: redo #1
    expect(await scores(s)).toEqual([[2, 1], [2, 2], [2, 1]]);
    const [summary] = await historySheets(s);
    expect(numbered(summary).map((r) => r[5] ?? null)).toEqual([null, null, null, null]); // #1 is active again
  });

  it("brings changes back when an undo-all is undone", async () => {
    let s = apply(await start(), { mode: "column", q: 1, score: 2 }, { mode: "undo_all" });
    expect(await scores(s)).toEqual([[0, 1], [0, 2], [2, 0]]);
    s = s.apply({ mode: "undo_entry", entry: 2 });
    expect(await scores(s)).toEqual([[2, 1], [2, 2], [2, 0]]);
  });

  it("refuses an undo that would change nothing", async () => {
    const s = apply(await start(),
      { mode: "cell", q: 1, row: 2, score: 2 }, // 1
      { mode: "cell", q: 1, row: 2, score: 1 }); // 2 replaces it
    expect(() => s.apply({ mode: "undo_entry", entry: 1 })).toThrow("later changes");
    expect(() => s.apply({ mode: "undo_entry", entry: 9 })).toThrow("isn't in the history");
  });

  it("leaves the previous version as it was", async () => {
    const before = await start();
    const after = before.apply({ mode: "column", q: 1, score: 2 });
    expect(before.history).toHaveLength(0);
    expect(before.state().rows.map((r) => r.cells[5])).toEqual([0, 0, 2]);
    expect(after.state().rows.map((r) => r.cells[5])).toEqual([2, 2, 2]);
  });
});

describe("with student info hidden", () => {
  it("gives the student's ID, never who, in the history and its file", async () => {
    let s = await start();
    s = s.apply({ mode: "cell", q: 2, row: 2, score: 2 });
    s = s.apply({ mode: "undo_entry", entry: 1 });

    const shown = s.state().history;
    expect(shown.map((e) => e.action)).toEqual(["Undid #1: Set Q2 to 2 (FP) for Sam Lee (101)", "Set Q2 to 2 (FP) for Sam Lee (101)"]);
    const hidden = s.state({ anonymous: true }).history;
    expect(hidden.map((e) => e.action)).toEqual(
      ["Undid #1: Set Q2 to 2 (FP) for student ID 1", "Set Q2 to 2 (FP) for student ID 1"]);
    expect(hidden[1].changes[0].student).toBe("student ID 1");

    const file = await historyDownload(s, { anonymous: true });
    const wb = await loadWorkbook(file.data);
    const text = JSON.stringify(["Summary", "Details"].map((n) => {
      const out: CellValue[] = [];
      wb.getWorksheet(n)!.eachRow((row) => row.eachCell((c) => { out.push(cellValue(c)); }));
      return out;
    }));
    for (const secret of ["Sam", "Lee", "101"]) expect(text).not.toContain(secret);
    expect(text).toContain("student ID 1");
    const details = wb.getWorksheet("Details")!;
    expect([1, 2, 3, 4, 5, 6, 7].map((c) => cellValue(details.getCell(1, c)))).toEqual(
      ["#", "Time", "Change", "Question", "Sheet row", "Old score", "New score"]);
  });
});

describe("changes from the grid", () => {
  it("edits by answer, one cell, undo and undo all", async () => {
    let s = await SummativeSession.open("scores.xlsx", await makeXlsx([["StudentID", "Q1", "Q1 Pts"], [1, "a", 2], [2, "b", 0], [3, "b", 1]]));
    s = s.apply({ q: 1, mode: "answer", answer: "b", score: 2 });
    let state = s.state();
    expect(state.rows.map((r) => r.cells[3])).toEqual([2, 2, 2]);
    expect(state.overrides.map((o) => [o.row, o.original])).toEqual([[3, "0"], [4, "1"]]);
    expect(state.history[0].action).toBe('Set Q1 to 2 (FP) for students who answered "b"');

    expect(() => s.apply({ q: 1, mode: "answer", answer: "zzz", score: 2 })).toThrow("No students matched");

    s = s.apply({ q: 1, mode: "cell", row: 2, score: 0 });
    state = s.state();
    expect(state.rows[0].cells[3]).toBe(0);
    expect(state.history[0].action).toBe("Set Q1 to 0 (NP) for 1"); // the student's ID names them
    s = s.apply({ mode: "undo_entry", entry: state.history[0].number });
    expect(s.state().rows[0].cells[3]).toBe(2);
    expect(s.state().history[0].kind).toBe("undo");

    s = s.apply({ mode: "undo_all" });
    const ws = await readXlsx((await buildDownload(s)).data);
    expect([2, 3, 4].map((r) => value(ws, r, 4))).toEqual([2, 0, 1]);
  });

  it("refuses changes it can't make", async () => {
    const s = await SummativeSession.open("s.xlsx", await makeXlsx([["StudentID", "Q1 Pts"], [1, 2]]));
    const bad = [
      { mode: "cell", q: 7, row: 2, score: 2 },
      { mode: "cell", q: 1, row: 2, score: 9 },
      { mode: "cell", q: 1, row: 99, score: 2 },
      { mode: "undo_all" },
      { mode: "redo_entry", entry: 1 },
    ] as Change[];
    for (const c of bad) expect(() => s.apply(c), JSON.stringify(c)).toThrow();
  });

  it("names downloads after the upload, and sorts them as shown", async () => {
    const s = await SummativeSession.open("scores.xlsx", await makeXlsx([["StudentID", "Q1", "Q1 Pts"], [1, "a", 0], [2, "b", 2]]));
    const file = await buildDownload(s, { sort: "number", hideInfo: true });
    expect(file.name).toBe("scores_analyzed.xlsx");
    expect((await readXlsx(file.data)).getColumn(1).hidden).toBe(true);
    const ids = async (rank: "asc" | "desc") => allValues(await readXlsx((await buildDownload(s, { rank })).data)).slice(1, 3).map((r) => r[0]);
    expect(await ids("desc")).toEqual([2, 1]);
    expect(await ids("asc")).toEqual([1, 2]);
  });
});
