// Formatives: removing columns, cleaning text, combining split columns, and the file's layout.
import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";

import { readCsv, csvCell, sheetTitle } from "./csv";
import { cleanUpload, cleanWorkbook, MAX_WIDTH, previewColPx } from "./formatives";
import { allValues, makeXlsx, readXlsx, type RowValues } from "./testing";
import { cleanText } from "./text";

const HEADER = ["ID", "StudentID", "Section IDs", "SectionNames", "Submitted",
  "Elapsed Time", "Attempt", "ItemID", "ItemType", "Response", "Notes"];
const enc = (s: string) => new TextEncoder().encode(s);
const rowsOf = async (data: Uint8Array) => allValues(await readXlsx(data));

describe("cleaning", () => {
  it("removes listed columns and keeps the rest aligned", async () => {
    const rows: RowValues[] = [HEADER, ...[0, 1, 2].map((i) => [i, 500 + i, 1, "S", "y", "1", 1, 9, "OE", `<p>Answer ${i}</p>`, `n${i}`])];
    const result = await cleanUpload(await makeXlsx(rows), "t.xlsx");
    expect(result.removed).toEqual(["ID", "Section IDs", "SectionNames", "Submitted", "Elapsed Time", "Attempt", "ItemID", "ItemType"]);
    expect(await rowsOf(result.data)).toEqual([
      ["StudentID", "Response", "Notes"], [500, "Answer 0", "n0"], [501, "Answer 1", "n1"], [502, "Answer 2", "n2"],
    ]);
    expect(result.name).toBe("t_cleaned.xlsx");
  });

  it("counts filled cells before and after", async () => {
    const result = await cleanUpload(await makeXlsx([["StudentID", "Response"], [1, "<p>kept</p>"], [2, "&nbsp;"]]), "t.xlsx");
    const c = result.checks[0];
    expect([c.before, c.after, c.emptied]).toEqual([6, 5, 1]);
  });

  it("converts a CSV upload", async () => {
    const result = await cleanUpload(enc('ItemID,Response\n1,"<b>hi</b>, there"\n'), "quiz.csv");
    const ws = await readXlsx(result.data);
    expect(allValues(ws)).toEqual([["Response"], ["hi, there"]]);
    expect(ws.name).toBe("quiz");
  });

  it("removes repeated columns, and sizes the preview", async () => {
    const result = await cleanUpload(await makeXlsx([["ID", "StudentID", "ItemID", "Q1", "ItemType", "ItemID", "Q2", "ItemType"],
      [1, 2, 3, "a", "x", 4, "b", "y"]]), "t.xlsx");
    expect(result.removed).toEqual(["ID", "ItemID", "ItemType", "ItemID", "ItemType"]);
    expect(result.merged).toEqual([]); // removed columns are never "combined"
    expect(previewColPx(result.widths)).toHaveLength(3);
    expect(result.rows).toEqual([["StudentID", "Q1", "Q2"], ["2", "a", "b"]]);
  });
});

describe("combining split columns", () => {
  it("combines columns with the same header", async () => {
    const data = enc("StudentID,Response,Notes,Response\n" +
      "1,Answer A,n1,\n" +
      "2,,n2,Answer B\n" +
      '3,<p></p>,n3,"Answer C, with a comma"\n' + // tags only = blank
      "4,Same,n4,Same\n" + // same in both: kept once
      "5,,n5,\n");
    const result = await cleanUpload(data, "quiz.csv");
    expect(await rowsOf(result.data)).toEqual([
      ["StudentID", "Response", "Notes"],
      [1, "Answer A", "n1"],
      [2, "Answer B", "n2"],
      [3, "Answer C, with a comma", "n3"],
      [4, "Same", "n4"],
      [5, null, "n5"],
    ]);
    expect(result.merged.map((m) => [m.header, m.count, m.conflicts])).toEqual([["Response", 2, []]]);
    expect(result.rows[0]).toHaveLength(3);
  });

  it("keeps different values from both, and reports them", async () => {
    const result = await cleanUpload(await makeXlsx([["StudentID", "Q1", "Q1", "Q1"], [1, "a", null, null], [2, "b", "c", null], [3, null, null, "d"]]), "t.xlsx");
    expect(await rowsOf(result.data)).toEqual([["StudentID", "Q1"], [1, "a"], [2, "b\nc"], [3, "d"]]);
    expect(result.merged.map((m) => [m.header, m.count, m.conflicts])).toEqual([["Q1", 3, [3]]]);
  });

  it("only combines exactly matching headers", async () => {
    const result = await cleanUpload(await makeXlsx([["Response", "response", "Response 2", " Response ", null, null], ["a", "b", "c", null, "x", "y"]]), "t.xlsx");
    // "Response" and " Response " match (spaces at the ends don't count); case and other text do
    expect((await rowsOf(result.data))[0]).toEqual(["Response", "response", "Response 2", null, null]);
    expect(result.merged.map((m) => [m.header, m.count])).toEqual([["Response", 2]]);
  });
});

describe("the cleaned file's layout", () => {
  it("wraps, top-aligns and fits columns", async () => {
    const ws = await readXlsx((await cleanUpload(await makeXlsx([["StudentID", "Response"], [1, "short"], [2, "long ".repeat(40)]]), "t.xlsx")).data);
    ws.eachRow((row) => row.eachCell((c) => {
      expect([c.alignment?.wrapText, c.alignment?.vertical]).toEqual([true, "top"]);
    }));
    expect(ws.getColumn(1).width).toBe(11); // "StudentID".length + 2
    expect(ws.getColumn(2).width).toBe(MAX_WIDTH);
  });

  it("clears fixed row heights", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("s");
    ws.addRows([["Response"], ["a long response"]]);
    ws.getRow(2).height = 15;
    const out = await readXlsx((await cleanWorkbook(wb)).data);
    expect(out.getRow(2).height).toBeUndefined();
  });

  it("makes the header row bold and shaded, in Calibri 11 for a CSV", async () => {
    const ws = await readXlsx((await cleanUpload(enc("StudentID,Response,,Notes\n1,<p>a</p>,,n\n"), "quiz.csv")).data);
    const header = [1, 2, 3, 4].map((c) => ws.getCell(1, c));
    expect(header.map((c) => c.value)).toEqual(["StudentID", "Response", null, "Notes"]);
    for (const c of header) { // the whole row, blank header cells included, so the band is unbroken
      expect(c.font.bold).toBe(true);
      expect((c.fill as ExcelJS.FillPattern).fgColor?.argb?.slice(-6)).toBe("E2E8F0");
      expect([c.alignment.wrapText, c.alignment.vertical]).toEqual([true, "top"]);
      for (const side of [c.border.left, c.border.right, c.border.top, c.border.bottom]) {
        expect([side?.style, side?.color?.argb?.slice(-6)]).toEqual(["thin", "94A3B8"]);
      }
      expect([c.font.name, c.font.size]).toEqual(["Calibri", 11]);
    }
    const body = ws.getCell("B2");
    expect([body.font?.bold, (body.fill as ExcelJS.FillPattern | undefined)?.pattern ?? "none", body.border?.bottom])
      .toEqual([undefined, "none", undefined]);
  });

  it("keeps the header's font from an Excel upload", async () => {
    const data = await makeXlsx([["Response"], ["a"]], (ws) => { ws.getCell("A1").font = { size: 14, color: { argb: "FFFF0000" } }; });
    const font = (await readXlsx((await cleanUpload(data, "t.xlsx")).data)).getCell("A1").font;
    expect([font.bold, font.size, font.color?.argb?.slice(-6)]).toEqual([true, 14, "FF0000"]);
  });

  it("keeps every other sheet, cleaned too", async () => {
    const wb = new ExcelJS.Workbook();
    wb.addWorksheet("One").addRows([["ItemID", "Response"], [1, "<p>a</p>"]]);
    wb.addWorksheet("Two").addRows([["Response", "ID"], ["<b>b</b>", 2]]);
    const out = new ExcelJS.Workbook();
    await out.xlsx.load((await cleanWorkbook(wb)).data as unknown as ArrayBuffer);
    expect(out.worksheets.map((w) => [w.name, allValues(w)])).toEqual([["One", [["Response"], ["a"]]], ["Two", [["Response"], ["b"]]]]);
  });
});

describe("reading CSVs", () => {
  const csv = (rows: (string | number)[][]) =>
    enc(rows.map((r) => r.map((v) => (/[",\n]/.test(String(v)) ? `"${String(v).replace(/"/g, '""')}"` : String(v))).join(",")).join("\r\n") + "\r\n");

  it("never shifts responses across columns", () => {
    const rows = [["StudentID", "Response", "Notes"], [1, "I said 'no', then 'yes', ok", "n1"],
      [2, "<span style='color:red'>Red, blue</span>", "n2"], [3, 'He said "hi"; then\nleft', "n3"], [4, "'Maybe'", "n4"]];
    const t = readCsv(csv(rows));
    expect(t.rows).toEqual(rows);
    expect(t.mismatched).toEqual([]);
  });

  it("reads tab-separated files", () => {
    expect(readCsv(enc("StudentID\tResponse\n1\ta, b\n")).rows).toEqual([["StudentID", "Response"], [1, "a, b"]]);
  });

  it("reads Windows-1252 files", () => {
    const bytes = new Uint8Array([...enc("Name,Answer\nJos"), 0xe9, ...enc(",caf"), 0xe9, ...enc(" "), 0x93, 0x80, 0x94, 0x0a]);
    expect(readCsv(bytes).rows[1]).toEqual(["José", "café \u201c\u20ac\u201d"]);
    // a byte Windows-1252 doesn't use: the file is read as Latin-1
    expect(readCsv(new Uint8Array([...enc("A\n"), 0x81, 0xe9, 0x0a])).rows[1]).toEqual(["\u0081é"]);
  });

  it("reads UTF-16 and UTF-8 files with a byte-order mark", () => {
    const text = "A,B\nü,2\n";
    const le = new Uint8Array([0xff, 0xfe, ...Array.from(text).flatMap((c) => [c.charCodeAt(0), 0])]);
    expect(readCsv(le).rows).toEqual([["A", "B"], ["ü", 2]]);
    expect(readCsv(new Uint8Array([0xef, 0xbb, 0xbf, ...enc(text)])).rows).toEqual([["A", "B"], ["ü", 2]]);
  });

  it("reports malformed lines", () => {
    expect(readCsv(enc("A,B\n1,2\n3,4,5\n")).mismatched).toEqual([3]);
  });

  it("names the sheet after the file", () => {
    expect(sheetTitle("Unit 3: Quiz?.csv")).toBe("Unit 3 Quiz");
    expect(sheetTitle("History.csv")).toBe("History 1");
    expect(sheetTitle("'quoted'.csv")).toBe("quoted");
  });

  it("converts numbers but keeps leading zeros", () => {
    expect([csvCell("2"), csvCell("1.5"), csvCell("007"), csvCell(""), csvCell("-0")]).toEqual([2, 1.5, "007", null, 0]);
  });
});

describe("cleaning text", () => {
  it("removes tags but keeps the text between them", () => {
    const html = '<p>The <b>bold</b> answer is <span style="color:red">red</span>.</p><ul><li>One</li><li>Two</li></ul>';
    expect(cleanText(html)).toBe("The bold answer is red.\nOne\nTwo");
  });
  it("removes HTML comments", () => expect(cleanText("<!-- note --><p>After</p>")).toBe("After"));
  it("keeps plain angle brackets", () => expect(cleanText("x < 5 and y > 3")).toBe("x < 5 and y > 3"));
  it("turns no-break spaces into spaces", () => expect(cleanText("a&nbsp;b¬†c d")).toBe("a b c d"));
  it("repairs a garbled apostrophe-s", () =>
    expect(cleanText("The teacher‚Äôs and student Äôs")).toBe("The teacher's and student 's"));
  it("empties a cell that only had tags", () => expect(cleanText("<p>&nbsp;</p>")).toBe(""));
  it("keeps long text in full", () => {
    const words = "word ".repeat(1000);
    expect(cleanText(`<p>${words}</p>`)).toBe(words.trim());
  });
});
