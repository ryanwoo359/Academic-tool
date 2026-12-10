// Summatives: scoring, colors, counts, totals, sorting and the downloaded file.
import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";

import { buildDownload, MAX_COL_WIDTH, MIN_COL_WIDTH, type DownloadOptions } from "./download";
import { outlineCells, wrappedLines } from "./excel";
import { SummativeSession } from "./session";
import { analyze, editTargets, passMarkFor, percents, remapFormula, shiftFormulaColumns, TOTAL_HEADERS, type Score } from "./summatives";
import { fillOf, headers, inkOf, makeXlsx, readXlsx, rowValues, type RowValues, value } from "./testing";

const HEADER = ["StudentID", "Last Name", "First Name", "Email",
  "Q3", "Q3 Pts", "Q1", "Q1 Pts", "Q2", "Q2 Pts", "Q2 EssayGraderFeedback", "Total"];
// In the app (and the download) an ID column goes just before the first question (Q3), so from
// column 5 on everything is one to the right: ID 5, Q3 6, Q3 Pts 7, Q1 8, Q1 Pts 9, Q2 10,
// Q2 Pts 11, feedback 12, Total 13, then the totals 14-18.
const WITH_ID = [...HEADER.slice(0, 4), "ID", ...HEADER.slice(4)];

const open = async (rows: RowValues[], editSheet?: (ws: ExcelJS.Worksheet) => void) =>
  SummativeSession.open("scores.xlsx", await makeXlsx(rows, editSheet));

function sampleRows(): RowValues[] {
  const rows: RowValues[] = [HEADER, [null, null, null, null, null, null, null, null, "N/A - Essay", null, null, null]];
  ([[2, 1, 0], [2, 2, 1], [0, 1, 2]] as const).forEach(([a, b, c], i) => {
    rows.push([i, "L", "F", "e@x", "a", a, "b", b, "essay", c, "fb", 9]);
  });
  return rows;
}
const sample = () => open(sampleRows());

const download = async (s: SummativeSession, opts: DownloadOptions = {}) => readXlsx((await buildDownload(s, opts)).data);

/** Change a question's score the way the grid does (null = back to the original). */
function change(s: SummativeSession, q: number, mode: "cell" | "column" | "answer", score: Score | null,
  row?: number, answer?: string): SummativeSession {
  const to = score ?? "original";
  if (mode === "cell") return s.apply({ mode, q, row: row!, score: to });
  if (mode === "column") return s.apply({ mode, q, score: to });
  return s.apply({ mode, q, answer: answer!, score: to });
}

describe("reading the sheet", () => {
  it("detects essay and multiple choice", async () => {
    const a = (await sample()).analysis;
    expect(Object.fromEntries([...a.questions].map(([n, q]) => [n, q.essay]))).toEqual({ 1: false, 2: true, 3: false });
    expect(a.questions.get(2)!.cols).toEqual([10, 11, 12]); // feedback column grouped with Q2
  });

  it("refuses a sheet without Pts columns", async () => {
    await expect(open([["A", "B"], [1, 2]])).rejects.toThrow("Q13 Pts");
  });

  it("recovers a missing Pts header", async () => {
    // Q2's Pts header is blank and an empty column follows it (as in a hand-edited export)
    const header = ["StudentID", "Q1", "Q1 Pts", "Q2", null, null, "Q2 EssayGraderFeedback", "Q3", "Q3 Pts"];
    const s = await open([header,
      ["ANSWER KEY -->", "A", null, "N/A - Essay", null, null, null, "C", null],
      [1, "A", 2, "essay", 1, null, "fb", "C", 2],
      [2, "B", 0, "essay", 2, null, "fb", "D", 0]]);
    const q2 = s.analysis.questions.get(2)!;
    expect([q2.essay, q2.ptsCol, Object.fromEntries(q2.scores)]).toEqual([true, 6, { 3: 1, 4: 2 }]);
    expect(s.analysis.inferred[0].note).toContain("Q2 Pts");
    expect(headers(await download(s, { sort: "mc_first" })).slice(0, 9)).toEqual(
      ["StudentID", "ID", "Q1", "Q1 Pts", "Q3", "Q3 Pts", "Q2", "Q2 Pts", "Q2 EssayGraderFeedback"]);
    // the answer key row isn't a student
    expect(s.analysis.keyRows).toEqual([2]);
    expect([...s.analysis.questions.get(1)!.answers.values()].sort()).toEqual(["A", "B"]);
    expect(editTargets(s.analysis, s.analysis.questions.get(1)!, "cell", 2)).toEqual([]);
  });
});

describe("colors and counts", () => {
  it("colors and counts scores", async () => {
    const ws = await download(await sample());
    expect(fillOf(ws, "G3")).toBe("C6EFCE"); // Q3 Pts = 2 -> green
    expect(fillOf(ws, "I3")).toBe("FFEB9C"); // Q1 Pts = 1 -> yellow
    expect(fillOf(ws, "K3")).toBe("FFC7CE"); // Q2 Pts = 0 -> red
    // count rows start two rows below the last student
    expect([7, 8, 9].map((r) => value(ws, r, 7))).toEqual([2, 0, 1]);
    expect(value(ws, 7, 5)).toBe("# of 2s (FP)"); // label in the first free visible column (ID)
    expect(value(ws, 7, 6)).toBeNull(); // answer column left blank
  });

  it("colors with Excel conditional formatting, in the classic fill-with-dark-text look", async () => {
    const ws = await download(await sample());
    // Q3 Pts (G), Q1 Pts (I), Q2 Pts (K): 2 green on dark green, 1 yellow on dark yellow, 0 red on dark red
    expect(["G3", "I3", "K3"].map((c) => [fillOf(ws, c), inkOf(ws, c)])).toEqual(
      [["C6EFCE", "006100"], ["FFEB9C", "9C5700"], ["FFC7CE", "9C0006"]]);
    expect((ws.getCell("G3").fill as ExcelJS.FillPattern | undefined)?.pattern).not.toBe("solid"); // a rule, not painted on
    // so it follows an edit made in Excel
    ws.getCell("G3").value = 0;
    expect([fillOf(ws, "G3"), inkOf(ws, "G3")]).toEqual(["FFC7CE", "9C0006"]);
    // a blank score isn't colored (Excel treats a blank as 0), nor is the essay-marker row above the students
    ws.getCell("I4").value = null;
    expect([fillOf(ws, "I4"), fillOf(ws, "K2")]).toEqual([null, null]);
    // the count rows keep fixed fills, with plain black text (only the scores get colored text)
    expect([7, 8, 9].map((r) => [fillOf(ws, `G${r}`), inkOf(ws, `G${r}`)])).toEqual(
      [["C6EFCE", null], ["FFEB9C", null], ["FFC7CE", null]]);
    expect(ws.getCell("G7").font.bold).toBe(true);
  });

  it("colors the final score and Passed by rules that follow edits", async () => {
    const ws = await download(await sample()); // pass mark 2: below 2 NP, 2 to 3 BP, above 3 FP
    expect([fillOf(ws, "Q3"), fillOf(ws, "R3"), fillOf(ws, "Q4"), fillOf(ws, "R4")]).toEqual(["FFC7CE", "FFC7CE", "FFEB9C", "FFEB9C"]);
    ws.getCell("Q3").value = 3.5;
    ws.getCell("R3").value = "FP";
    expect([fillOf(ws, "Q3"), inkOf(ws, "Q3"), fillOf(ws, "R3")]).toEqual(["C6EFCE", "006100", "C6EFCE"]);
    ws.getCell("Q4").value = 2; // exactly the pass mark is BP
    expect(fillOf(ws, "Q4")).toBe("FFEB9C");
  });

  it("replaces its own rules, not adds to them, when its own file is opened again", async () => {
    const first = (await buildDownload(await sample())).data;
    // the same file without its rules, to compare against
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(first);
    wb.worksheets[0].removeConditionalFormatting(() => false); // keeps none
    const stripped = new Uint8Array(await wb.xlsx.writeBuffer());
    const refs = async (data: Uint8Array) => {
      const ws = await readXlsx((await buildDownload(await SummativeSession.open("again.xlsx", data))).data);
      return (ws as unknown as { conditionalFormattings: { ref: string }[] }).conditionalFormattings.map((c) => c.ref);
    };
    expect(await refs(first)).toEqual(await refs(stripped));
  });

  it("adds a point biserial row under the counts", async () => {
    const s = await sample();
    const ws = await download(s);
    // Q3 scores [2, 2, 0] against each student's total [3, 5, 3]
    // rows 7-9 counts, 10-12 percentages, 13 point biserial
    expect(value(ws, 13, 5)).toBe("Point biserial");
    expect(value(ws, 13, 7)).toBe(0.5);
    expect(s.analysis.questions.get(3)!.pointBiserial).toBe(0.5);
    expect(ws.getCell(13, 7).numFmt).toBe("0.00");
    expect(value(ws, 13, 6)).toBeNull();
  });

  it("adds each score's share of the question, adding up to 100%", async () => {
    const ws = await download(await sample());
    // Q3 Pts (column 7): two 2s and one 0 -> 67%, 0%, 33%
    expect([10, 11, 12].map((r) => value(ws, r, 5))).toEqual(["% FP", "% BP", "% NP"]);
    expect([10, 11, 12].map((r) => value(ws, r, 7))).toEqual([0.67, 0, 0.33]);
    expect(ws.getCell(10, 7).numFmt).toBe("0%");
    expect(fillOf(ws, "G10")).toBe("C6EFCE");
    const q3 = (await sample()).state().questions.find((q) => q.q === 3)!;
    expect(q3.percents).toEqual({ 2: 67, 1: 0, 0: 33 });
  });

  it("rounds percentages so they always add up to 100", () => {
    expect(percents({ 2: 1, 1: 1, 0: 1 })).toEqual({ 2: 34, 1: 33, 0: 33 }); // 33.3 each
    expect(percents({ 2: 8, 1: 1, 0: 1 })).toEqual({ 2: 80, 1: 10, 0: 10 });
    expect(percents({ 2: 2, 1: 2, 0: 3 })).toEqual({ 2: 29, 1: 28, 0: 43 }); // 28.6, 28.6, 42.9
    expect(percents({ 2: 0, 1: 0, 0: 0 })).toBeNull();
    for (let n = 1; n <= 40; n++) {
      for (let a = 0; a <= n; a++) {
        const p = percents({ 2: a, 1: Math.floor((n - a) / 2), 0: n - a - Math.floor((n - a) / 2) })!;
        expect(p[2] + p[1] + p[0]).toBe(100);
      }
    }
  });

  it("shows N/A when everyone scores the same", async () => {
    const ws = await download(await open([["StudentID", "Q1 Pts", "Q2 Pts"], [1, 2, 0], [2, 2, 2]]));
    expect(value(ws, 11, 2)).toBe("Point biserial"); // in the ID column (StudentID can be hidden)
    expect(value(ws, 11, 3)).toBe("N/A");
  });
});

describe("totals, final score and passing", () => {
  it("adds each student's totals, final score and pass", async () => {
    const s = await sample(); // 3 scored questions -> 70% is 2.1, rounded to 2
    const ws = await download(s);
    expect(headers(ws).slice(13)).toEqual(TOTAL_HEADERS);
    expect([s.analysis.questionCount, s.analysis.passMark]).toEqual([3, 2]);
    expect([3, 4, 5].map((r) => rowValues(ws, r, 14, 18))).toEqual(
      [[1, 1, 1, 1.5, "NP"], [2, 1, 0, 2.5, "BP"], [1, 1, 1, 1.5, "NP"]]); // Passed is the final score's band
    expect(value(ws, 2, 14)).toBeNull(); // the essay-marker row has no scores
    expect(fillOf(ws, "R4")).toBe("FFEB9C"); // Passed "BP" is yellow, like its final score
    expect(ws.getCell(1, 14).font.bold).toBe(true);
  });

  it("scales the pass mark with the number of questions", async () => {
    const header = ["StudentID", ...Array.from({ length: 25 }, (_, i) => `Q${i + 1} Pts`)];
    const exactly = [1, ...Array(17).fill(2), 1, ...Array(7).fill(0)]; // 17 + 0.5 = 17.5 -> pass
    const under = [2, ...Array(17).fill(2), ...Array(8).fill(0)]; // 17 -> not passing
    const s = await open([header, exactly, under]);
    const ws = await download(s);
    expect(s.analysis.passMark).toBe(17.5);
    expect(rowValues(ws, 2, 28, 32)).toEqual([17, 1, 7, 17.5, "BP"]);
    expect(rowValues(ws, 3, 28, 32)).toEqual([17, 0, 8, 17, "NP"]);
  });

  it("colors the final score by band", async () => {
    const header = ["StudentID", ...Array.from({ length: 25 }, (_, i) => `Q${i + 1} Pts`)];
    const finals: [number, string][] = [[17, "FFC7CE"], [17.5, "FFEB9C"], [18.5, "FFEB9C"], [19, "C6EFCE"]];
    const rows: RowValues[] = [header];
    for (const [final] of finals) { // each final score from 2s and at most one 1
      const twos = Math.floor(final), ones = final % 1 ? 1 : 0;
      rows.push([1, ...Array(twos).fill(2), ...Array(ones).fill(1), ...Array(25 - twos - ones).fill(0)]);
    }
    const ws = await download(await open(rows));
    finals.forEach(([final, color], i) => {
      expect(value(ws, i + 2, 31)).toBe(final);
      expect(fillOf(ws, `AE${i + 2}`)).toBe(color);
    });
  });
});

describe("sorting questions", () => {
  it("keeps each question's columns together", async () => {
    const s = await sample();
    const tail = async (sort: DownloadOptions["sort"]) => headers(await download(s, { sort })).slice(5, -TOTAL_HEADERS.length);
    expect(await tail("original")).toEqual(HEADER.slice(4));
    expect(await tail("number")).toEqual(["Q1", "Q1 Pts", "Q2", "Q2 Pts", "Q2 EssayGraderFeedback", "Q3", "Q3 Pts", "Total"]);
    expect(await tail("mc_first")).toEqual(["Q1", "Q1 Pts", "Q3", "Q3 Pts", "Q2", "Q2 Pts", "Q2 EssayGraderFeedback", "Total"]);
    expect(await tail("essay_first")).toEqual(["Q2", "Q2 Pts", "Q2 EssayGraderFeedback", "Q1", "Q1 Pts", "Q3", "Q3 Pts", "Total"]);
  });

  it("never moves questions past other columns", async () => {
    // MC block, a total column, then an essay and an MC question with an empty spacer between
    const header = ["StudentID", "Q2", "Q2 Pts", "Q1", "Q1 Pts", "MCQ TOTAL", "Q4", "Q4 Pts", null, "Q3", "Q3 Pts"];
    const s = await open([header, [null, "x", null, "x", null, null, "N/A - Essay", null, null, "y", null],
      [1, "a", 2, "b", 1, "=COUNTIF(C3:E3,2)", "essay", 0, null, "c", 2]]);
    expect(headers(await download(s))).toEqual(["StudentID", "ID", ...header.slice(1), ...TOTAL_HEADERS]);
    // nothing crosses MCQ TOTAL; the empty spacer moves to the end of its block
    const mc = await download(s, { sort: "mc_first" });
    expect(headers(mc)).toEqual(["StudentID", "ID", "Q1", "Q1 Pts", "Q2", "Q2 Pts", "MCQ TOTAL", "Q3", "Q3 Pts", "Q4", "Q4 Pts", null, ...TOTAL_HEADERS]);
    // a formula over the whole block moved over with the ID column, and isn't changed by the sort
    expect(value(mc, 3, 7)).toBe("=COUNTIF(D3:F3,2)");
    expect(headers(await download(s, { sort: "essay_first" }))).toEqual(
      ["StudentID", "ID", "Q1", "Q1 Pts", "Q2", "Q2 Pts", "MCQ TOTAL", "Q4", "Q4 Pts", "Q3", "Q3 Pts", null, ...TOTAL_HEADERS]);
  });

  it("points formulas at the moved columns", () => {
    const m = new Map([[8, 3], [3, 8]]); // column H moved to C and C to H
    expect(remapFormula('=COUNTIF(H3:H127,"=1")', m)).toBe('=COUNTIF(C3:C127,"=1")');
    expect(remapFormula("=$H$3+C3*2", m)).toBe("=$C$3+H3*2");
    expect(remapFormula("=COUNTIF(C3:H3,2)", m)).toBe("=COUNTIF(C3:H3,2)"); // multi-column range kept
    expect(remapFormula('=Sheet2!H3&"H3"', m)).toBe('=Sheet2!H3&"H3"'); // other sheet / text untouched
    expect(remapFormula("=SUM(H3)+LOG10(4)", m)).toBe("=SUM(C3)+LOG10(4)");
    expect(remapFormula("H3+C3", m)).toBe("C3+H3"); // ExcelJS keeps formulas without the "="
  });

  it("keeps changed scores and their notes when sorting", async () => {
    const s = change(await sample(), 2, "cell", 2, 3);
    const ws = await download(s, { sort: "essay_first" });
    const pts = headers(ws).indexOf("Q2 Pts") + 1;
    expect(value(ws, 3, pts)).toBe(2);
    expect(String(ws.getCell(3, pts).note)).toContain("Original: 0");
  });
});

describe("hiding columns", () => {
  it("hides student info", async () => {
    const ws = await download(await sample(), { sort: "mc_first", hideInfo: true });
    expect([1, 2, 3, 4, 5].map((c) => !!ws.getColumn(c).hidden)).toEqual([true, true, true, true, false]);
  });

  it("hides essay text but keeps the essay's Pts", async () => {
    const s = await sample();
    const ws = await download(s, { hideEssay: true });
    const hidden = Array.from({ length: 13 }, (_, i) => i + 1).filter((c) => ws.getColumn(c).hidden);
    expect(hidden).toEqual([10, 12]); // Q2 answer + Q2 EssayGraderFeedback; Q2 Pts stays
    expect(s.state().columns.filter((c) => c.essayText).map((c) => c.header)).toEqual(["Q2", "Q2 EssayGraderFeedback"]);
  });
});

describe("changing scores by hand", () => {
  it("recounts after changing one cell, and notes the original", async () => {
    const s = change(await sample(), 3, "cell", 2, 5); // 3rd student, Q3 Pts was 0
    const ws = await download(s);
    expect(value(ws, 5, 7)).toBe(2);
    expect(fillOf(ws, "G5")).toBe("C6EFCE");
    expect(String(ws.getCell("G5").note)).toContain("Original: 0");
    expect([7, 8, 9].map((r) => value(ws, r, 7))).toEqual([3, 0, 0]);
    expect(value(ws, 13, 7)).toBe("N/A"); // everyone has 2 now
    // back to the original score removes the change
    const back = change(s, 3, "cell", null, 5);
    expect(back.analysis.overrides.size).toBe(0);
    expect(value(await download(back), 5, 7)).toBe(0);
  });

  it("gives full credit for a whole question", async () => {
    const s = change(await sample(), 2, "column", 2);
    const ws = await download(s);
    expect([3, 4, 5].map((r) => value(ws, r, 11))).toEqual([2, 2, 2]);
    expect(value(ws, 2, 11)).toBeNull(); // the "N/A - Essay" row isn't a student
    expect(s.analysis.overrides.size).toBe(2); // the student who already had 2 isn't an override
  });

  it("gives full credit by answer", async () => {
    let s = await open([["StudentID", "Q1", "Q1 Pts"], [1, "A", 2], [2, "B", 0], [3, "B", 0], [4, "C", 0]]);
    expect([...s.analysis.questions.get(1)!.answers.values()].sort()).toEqual(["A", "B", "B", "C"]);
    s = change(s, 1, "answer", 2, undefined, "B");
    const ws = await download(s);
    expect([2, 3, 4, 5].map((r) => value(ws, r, 4))).toEqual([2, 2, 2, 0]);
  });
});

describe("sorting students by final score", () => {
  // finals: row 2 -> 1.5, row 3 -> 1, row 4 -> 2, row 5 -> 1 (tie with row 3)
  const rankedRows: RowValues[] = [["StudentID", "Q1 Pts", "Q2 Pts", "Row total"],
    ["a", 2, 1, "=B2+C2"], ["b", 1, 1, "=B3+C3"], ["c", 2, 2, "=B4+C4"], ["d", 0, 2, "=B5+C5"]];
  const columnA = (ws: ExcelJS.Worksheet) => [2, 3, 4, 5].map((r) => value(ws, r, 1));

  it("moves whole rows", async () => {
    const s = await open(rankedRows);
    expect(columnA(await download(s, { rank: "original" }))).toEqual(["a", "b", "c", "d"]);
    expect(columnA(await download(s, { rank: "asc" }))).toEqual(["b", "d", "a", "c"]); // ties keep their order
    const ws = await download(s, { rank: "desc" });
    expect(columnA(ws)).toEqual(["c", "a", "b", "d"]);
    // the whole row moved: its ID, scores, colors, totals, and formulas pointing at their own row
    expect(rowValues(ws, 2, 1, 10)).toEqual(["c", 3, 2, 2, "=C2+D2", 2, 0, 0, 2, "BP"]);
    expect(fillOf(ws, "C2")).toBe("C6EFCE");
    expect(value(ws, 7, 2)).toBe("# of 2s (FP)"); // count rows stay below the students
    expect(columnA(await download(s, { rank: "bogus" as never }))).toEqual(["a", "b", "c", "d"]);
  });

  it("follows changed scores", async () => {
    const s = change(await open(rankedRows), 1, "cell", 0, 4);
    expect(s.analysis.finals.get(4)).toBe(1); // c dropped from 2 to 1 and now ties b and d
    expect(columnA(await download(s, { rank: "desc" }))).toEqual(["a", "b", "c", "d"]);
  });
});

describe("the downloaded file's layout", () => {
  it("fits column widths to their content", async () => {
    const rows: RowValues[] = [["Label", "Q1", "Q1 Pts", "Q2", "Q2 Pts", "Q2 EssayGraderFeedback"],
      [null, "C", null, "N/A - Essay", null, null],
      ["x", "C", 2, "a very long essay answer ".repeat(10), 1, "good"]];
    const s = await open(rows, (ws) => { for (let c = 1; c <= 6; c++) ws.getColumn(c).width = 3; });
    for (const sort of ["original", "essay_first"] as const) {
      const ws = await download(s, { sort });
      const width = (h: string) => ws.getColumn(headers(ws).indexOf(h) + 1).width;
      expect(width("Label")).toBe("Point biserial".length + 2); // summary labels fit
      expect(width("Q1 Pts")).toBe("Q1 Pts".length + 2);
      expect(width("Q2 EssayGraderFeedback")).toBe("Q2 EssayGraderFeedback".length + 2);
      expect(width("Q2")).toBe(MAX_COL_WIDTH); // long essays are capped
      expect(width("Q1")).toBe(MIN_COL_WIDTH);
    }
  });

  it("fits row heights to their content", async () => {
    expect(wrappedLines("hello world", 20)).toBe(1);
    expect(wrappedLines("hello world", 5)).toBe(2);
    expect(wrappedLines("a".repeat(25), 10)).toBe(3);
    expect(wrappedLines("x\n\ny", 10)).toBe(3);

    const s = await open([["StudentID", "Q1", "Q1 Pts", "Q2", "Q2 Pts"], [null, null, null, "N/A - Essay", null],
      [1, "A", 2, "word ".repeat(100), 1], [2, "B", 0, "short", 2]], (ws) => {
      for (const r of [3, 4]) {
        ws.getRow(r).height = 300; // tall fixed heights in the upload
        ws.getCell(r, 4).alignment = { wrapText: true };
      }
    });
    const ws = await download(s);
    expect(ws.getRow(4).height).toBeLessThan(20); // one line, not the old 300
    expect(ws.getRow(3).height).toBeGreaterThan(60); // fits the long essay at the fitted width
    expect(ws.getRow(3).height).toBeLessThan(300);
    expect((await download(s, { hideEssay: true })).getRow(3).height).toBeLessThan(20); // hidden essay text doesn't count
  });

  it("outlines every cell", async () => {
    const s = await sample(); // header, essay-marker row, 3 students; spacer row 6; count rows 7-13
    for (const opts of [{}, { sort: "essay_first", rank: "desc" }] as DownloadOptions[]) {
      const ws = await download(s, opts);
      const lastCol = headers(ws).length;
      const sides = (r: number, c: number) => {
        const b = ws.getCell(r, c).border ?? {};
        return [b.left?.style, b.right?.style, b.top?.style, b.bottom?.style];
      };
      for (const r of [1, 2, 3, 4, 5, 7, 8, 9, 10, 11, 12, 13]) {
        for (let c = 1; c <= lastCol; c++) {
          expect(sides(r, c), `${r}:${c}`).toEqual(["thin", "thin", "thin", "thin"]);
          expect(ws.getCell(r, c).border.left?.color?.argb?.slice(-6)).toBe("BFBFBF");
        }
      }
      for (let c = 1; c <= lastCol; c++) expect(sides(6, c)).toEqual([undefined, undefined, undefined, undefined]);
      if (!opts.sort) expect(fillOf(ws, "G3")).toBe("C6EFCE"); // colors are kept
      expect(ws.views[0]?.showGridLines).not.toBe(false);
    }
  });

  it("keeps borders a cell already has", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("s");
    ws.getCell("A1").border = { bottom: { style: "thick", color: { argb: "FF000000" } } };
    ws.getCell("B1").value = 1;
    outlineCells(ws, 1, 1, 2);
    expect(ws.getCell("A1").border.bottom?.style).toBe("thick");
    expect(ws.getCell("A1").border.top?.style).toBe("thin");
    expect(ws.getCell("B1").border.left?.style).toBe("thin");
  });

  it("keeps the header row's font on the headers it adds, in bold", async () => {
    const s = await open(sampleRows(), (ws) => { ws.getRow(1).font = { name: "Arial", size: 14 }; });
    const ws = await download(s);
    const final = headers(ws).indexOf("Final Score") + 1;
    expect(ws.getCell(1, final).font).toMatchObject({ name: "Arial", size: 14, bold: true });
  });

  it("changes one cell's colors without touching cells that shared its style", async () => {
    // cells that look the same share one style in ExcelJS; coloring a score mustn't color the others
    const s = await open([["StudentID", "Q1 Pts"], [1, 2], [2, 0]], (ws) => {
      for (const a of ["A2", "A3", "B2", "B3"]) ws.getCell(a).font = { name: "Arial", size: 10 };
    });
    const ws = await download(s);
    expect([fillOf(ws, "A2"), fillOf(ws, "C2"), fillOf(ws, "C3")]).toEqual([null, "C6EFCE", "FFC7CE"]);
    expect(ws.getCell("A2").font.name).toBe("Arial");
  });
});

it("rounds the pass mark to the nearest 0.5", () => {
  // 70% of the questions: 12.6 -> 12.5, 16.8 -> 17, 16.1 -> 16, 17.5 stays, 2.1 -> 2, 9.8 -> 10, 0.7 -> 0.5
  expect([18, 24, 23, 25, 3, 14, 1].map(passMarkFor)).toEqual([12.5, 17, 16, 17.5, 2, 10, 0.5]);
});

it("explains a rounded pass mark", async () => {
  const header = ["StudentID", ...Array.from({ length: 18 }, (_, i) => `Q${i + 1} Pts`)];
  const st = (await open([header, [1, ...Array(18).fill(2)]])).state();
  expect([st.pass.mark, st.pass.bpUpTo]).toEqual([12.5, 13.5]);
  expect(st.pass.note).toContain("Passing is 70% of 18 questions (12.6, rounded to the nearest 0.5): 12.5 or higher");
});

describe("bonus and omitted questions", () => {
  // 25 questions; the student has 17 twos and one 1 (Q18): final 17.5
  const header = ["StudentID", ...Array.from({ length: 25 }, (_, i) => `Q${i + 1} Pts`)];
  const rows: RowValues[] = [header, [1, ...Array(17).fill(2), 1, ...Array(7).fill(0)], [2, ...Array(25).fill(1)]];
  const status = (s: SummativeSession, q: number, to: "count" | "bonus" | "omit") => s.apply({ mode: "status", q, status: to });

  it("bonus: not counted toward the pass mark, but its points still count", async () => {
    let s = await open(rows);
    expect([s.state().pass.mark, s.state().pass.bpUpTo, s.analysis.finals.get(2)]).toEqual([17.5, 18.5, 17.5]);
    s = status(s, 25, "bonus");
    const st = s.state();
    expect([st.pass.questions, st.pass.mark, st.pass.bpUpTo, st.pass.bonus, st.pass.omitted]).toEqual([24, 17, 18, [25], []]); // 16.8 -> 17
    expect(s.analysis.finals.get(2)).toBe(17.5); // the student's final score doesn't change
    expect(st.pass.note).toContain("Passing is 70% of 24 questions (Q25 is a bonus question");
    expect(st.columns.find((c) => c.header === "Q25 Pts")!.status).toBe("bonus");
    expect(st.questions.find((q) => q.q === 25)!.status).toBe("bonus");
    // in the download: final 17.5 is now in the BP band (17-18), so it's yellow and passes
    const ws = await download(s);
    expect(rowValues(ws, 2, 31, 32)).toEqual([17.5, "BP"]);
    expect(fillOf(ws, "AE2")).toBe("FFEB9C");
  });

  it("omit: left out of the pass mark, the final score and the totals", async () => {
    let s = await open(rows);
    s = status(s, 18, "omit"); // the first student's only 1
    const st = s.state();
    expect([st.pass.questions, st.pass.mark, st.pass.omitted, st.pass.bonus]).toEqual([24, 17, [18], []]);
    expect(s.analysis.finals.get(2)).toBe(17); // 17 twos; the 1 on Q18 no longer counts
    expect(s.analysis.finals.get(3)).toBe(12); // 24 ones count, not 25
    expect(st.pass.note).toContain("Q18 is omitted");
    const ws = await download(s);
    expect(rowValues(ws, 2, 28, 32)).toEqual([17, 0, 7, 17, "BP"]); // 2s / 1s / 0s leave Q18 out
    expect(headers(ws)).toContain("Q18 Pts (Omitted)");
    // its own column still shows its scores and counts
    expect(s.analysis.questions.get(18)!.scores.get(2)).toBe(1);
  });

  it("are logged, and can be undone and redone", async () => {
    let s = status(await open(rows), 3, "bonus");
    expect(s.state().history[0]).toMatchObject({ action: "Made Q3 a bonus question", kind: "status", canUndo: true, changeCount: 0 });
    s = s.apply({ mode: "undo_entry", entry: 1 });
    expect([s.state().pass.mark, s.state().pass.bonus]).toEqual([17.5, []]);
    s = s.apply({ mode: "redo_entry", entry: 1 });
    expect(s.state().pass.mark).toBe(17);
    s = status(s, 3, "omit");
    expect(s.state().history[0].action).toBe("Omitted Q3");
    expect([s.state().pass.bonus, s.state().pass.omitted]).toEqual([[], [3]]);
    s = status(s, 3, "count");
    expect(s.state().history[0].action).toBe("Counted Q3 again");
    expect(() => status(s, 3, "count")).toThrow("already counted");
  });

  it("say so in the downloaded headers, and are recognized when that file is opened again", async () => {
    const s = status(status(await open(rows), 25, "bonus"), 24, "omit");
    const file = await buildDownload(s);
    const h = headers(await readXlsx(file.data));
    expect([h.includes("Q25 Pts (Bonus)"), h.includes("Q24 Pts (Omitted)")]).toEqual([true, true]);
    const again = await SummativeSession.open("again.xlsx", file.data);
    expect([again.state().pass.bonus, again.state().pass.omitted, again.state().pass.mark]).toEqual([[25], [24], 16]); // 16.1 -> 16
    // counted again: the header goes back to plain
    const plain = status(again, 25, "count");
    expect(headers(await readXlsx((await buildDownload(plain)).data))).toContain("Q25 Pts");
  });

  it("can't take away the last counted question", async () => {
    const s = await open([["StudentID", "Q1 Pts", "Q2 Pts"], [1, 2, 0]]);
    const one = status(s, 1, "omit");
    expect(one.state().pass).toMatchObject({ questions: 1, mark: 0.5 }); // 0.7 -> 0.5
    expect(() => status(one, 2, "bonus")).toThrow("At least one question");
    expect(() => status(one, 2, "omit")).toThrow("At least one question");
  });
});

describe("the ID column", () => {
  it("numbers the students from 1, just before the first question", async () => {
    const s = await sample();
    const ws = await download(s);
    expect(headers(ws).slice(0, 13)).toEqual(WITH_ID);
    // row 2 is the "N/A - Essay" marker row, not a student
    expect([2, 3, 4, 5].map((r) => value(ws, r, 5))).toEqual([null, 1, 2, 3]);
    expect(s.state().rows.map((r) => r.id)).toEqual([null, 1, 2, 3]);
    expect(s.state().columns[4]).toMatchObject({ header: "ID", role: "other", hideable: false });
  });

  it("leaves answer-key rows out and keeps each student's ID when sorting", async () => {
    const s = await open([["Name", "Q1", "Q1 Pts", "Q2 Pts"], ["ANSWER KEY", "A", 2, 2],
      ["Ann", "A", 2, 0], ["Bo", "B", 0, 0], ["Cy", "A", 2, 2]]);
    const byRank = await download(s, { rank: "desc", sort: "number" });
    expect([2, 3, 4, 5].map((r) => rowValues(byRank, r, 1, 2))).toEqual([["ANSWER KEY", null], ["Cy", 3], ["Ann", 1], ["Bo", 2]]);
  });

  it("takes its header style from the header it moves over", async () => {
    const s = await open([["Name", "Q1 Pts"], ["a", 2]], (ws) => { ws.getCell("B1").font = { name: "Arial", size: 14, italic: true }; });
    const font = (await download(s)).getCell("B1").font;
    expect([font.name, font.size, font.italic]).toEqual(["Arial", 14, true]);
  });

  it("moves formulas and merged cells over with their columns", async () => {
    expect(shiftFormulaColumns("=SUM(B2:F2)+$C$1-A1", 3)).toBe("=SUM(B2:G2)+$D$1-A1");
    expect(shiftFormulaColumns("=SUM(D:D)/COUNT(A:C)", 3)).toBe("=SUM(E:E)/COUNT(A:D)");
    expect(shiftFormulaColumns('=Sheet2!C1&"C1"', 3)).toBe('=Sheet2!C1&"C1"');
    const s = await open([["Name", "Notes", "x", "Q1 Pts", "Total"], ["a", "n", null, 2, "=D2*2"]], (ws) => ws.mergeCells("B1:C1"));
    const ws = await download(s);
    expect(headers(ws).slice(0, 5)).toEqual(["Name", "Notes", null, "ID", "Q1 Pts"]);
    expect(ws.getCell("C1").type).toBe(ExcelJS.ValueType.Merge); // B1:C1 is still merged
    expect(value(ws, 2, 6)).toBe("=E2*2");
  });
});

it("analyzes plain values without opening Excel", () => {
  const a = analyze({ values: [["StudentID", "Q1 Pts"], [1, "2"], [2, " 1 "], [3, "x"]], rows: 4, cols: 2 });
  expect(Object.fromEntries(a.questions.get(1)!.scores)).toEqual({ 2: 2, 3: 1 });
  expect([...a.finals]).toEqual([[2, 1], [3, 0.5]]);
});
