// The data the live grid is drawn from, and the fixture the grid's own tests use
// (src/summatives/model.test.ts), so they run against the real shape of the data.
//
// Regenerate the fixture after changing what the state contains:
//     UPDATE_FIXTURES=1 npm run test:ui
import fs from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

import { SummativeSession } from "./session";
import { makeXlsx, type RowValues } from "./testing";

const FIXTURE = fileURLToPath(new URL("../summatives/fixtures/sample-state.json", import.meta.url));

const ROWS: RowValues[] = [
  ["StudentID", "Last Name", "First Name", "Q1", "Q1 Pts", "Q2", "Q2 Pts", "Q3", "Q3 Pts",
    "Q3 EssayGraderFeedback", "Q4", "Q4 Pts", "Q5", "Q5 Pts"],
  ["ANSWER KEY", null, null, "A", 2, "B", 2, "N/A - Essay", 2, null, "C", 2, "D", 2],
  [101, "Lee", "Sam", "A", 2, "B", 2, "essay", 1, "ok", "C", 2, "D", 2],
  [102, "Diaz", "Ana", "B", 0, "B", 2, "essay", 2, "good", "A", 0, "D", 2],
  [103, "Kim", "Jo", "A", 2, "C", 0, "essay", 0, "weak", "C", 2, "B", 0],
  [104, "Ng", "Al", "A", 2, "B", 2, "essay", 1, "ok", "C", 2, "D", 2],
  [105, "Ruiz", "Bo", "C", 0, "A", 0, "essay", 1, "meh", "B", 0, "A", 0],
  [106, "Ito", "Cy", "A", 2, "B", 2, "essay", 2, "great", null, null, "D", 2],
];

const sample = async () => (await SummativeSession.open("sample.xlsx", await makeXlsx(ROWS))).state();

describe("the grid's data", () => {
  it("describes columns and rows", async () => {
    const state = await sample();
    const cols = Object.fromEntries(state.columns.map((c) => [String(c.header), c]));
    expect([cols["Q3 Pts"].role, cols["Q3 Pts"].essay, cols["Q3 Pts"].essayText]).toEqual(["pts", true, false]);
    expect(cols["Q3"].essayText).toBe(true);
    expect(cols["Q3 EssayGraderFeedback"].role).toBe("feedback");
    expect(cols["Last Name"].hideable).toBe(true);
    expect(cols["Final Score"].total).toBe("final");
    expect(state.rows.map((r) => r.key)).toEqual([true, false, false, false, false, false, false]);
    expect(state.rows[1].name).toBe("Sam Lee (101)");
    expect(state.columnOrders.essay_first.slice(3, 10)).toEqual([4, 9, 10, 11, 5, 6, 7]); // ID (4) stays before the questions
  });

  it("carries the numbers and colors", async () => {
    const state = await sample(); // 5 questions -> pass mark 3.5, BP band 3.5 to 4.5
    const col = Object.fromEntries(state.columns.map((c) => [String(c.header), c.col - 1]));
    const [, sam, ana, , , ruiz, ito] = state.rows;

    expect([sam.final, sam.cells[col["Final Score"]]]).toEqual([4.5, 4.5]);
    expect(sam.fills[col["Final Score"]]).toBe(1); // 4.5 is BP: yellow
    expect([ana.final, ana.fills[col["Final Score"]]]).toEqual([3, 0]); // under 3.5: red
    expect(ito.fills[col["Final Score"]]).toBe(1); // exactly 4: yellow
    expect([sam.fills[col["Passed"]], ruiz.fills[col["Passed"]]]).toEqual([1, 0]); // BP / NP, the final score's band
    expect([sam.fills[col["Q3 Pts"]], ruiz.fills[col["Q1 Pts"]]]).toEqual([1, 0]);
    expect(sam.fills[col["Q1"]]).toBeNull(); // answers aren't colored
    expect(state.rows[0].final).toBeNull(); // the answer key isn't a student

    const q1 = state.questions[0];
    expect([q1.q, q1.col]).toEqual([1, col["Q1 Pts"] + 1]);
    expect(q1.counts).toEqual({ 2: 5, 1: 0, 0: 2 });
    expect(q1.pointBiserial).toBe(0.68);
    expect(q1.answers).toEqual([["A", 4], ["B", 1], ["C", 1]]); // answer key row left out
    expect(state.questions[2].essay).toBe(true);
    expect(state.questions[2].answers).toEqual([]);
    expect([state.pass.mark, state.pass.bpUpTo, state.pass.questions]).toEqual([3.5, 4.5, 5]);
    expect(state.pass.note).toContain("3.5 or higher");
    expect(state.fixes).toEqual([]);
  });

  it("keeps the grid's test fixture current", async () => {
    const data = await sample();
    if (process.env.UPDATE_FIXTURES) fs.writeFileSync(FIXTURE, JSON.stringify(data, null, 1) + "\n");
    expect(fs.existsSync(FIXTURE), "run with UPDATE_FIXTURES=1 to create the grid's fixture").toBe(true);
    expect(JSON.parse(fs.readFileSync(FIXTURE, "utf8")), "the grid's data changed: rerun with UPDATE_FIXTURES=1").toEqual(
      JSON.parse(JSON.stringify(data)));
  });
});
