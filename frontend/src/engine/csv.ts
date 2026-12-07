// Read a CSV file, cell for cell.
//
// The file is read the way Excel reads a CSV: commas separate fields and only
// double quotes (") group a field. Nothing is guessed, so apostrophes, commas
// or HTML inside a quoted response can never split it across columns.
// (The parsing follows Python's csv module, which the app used before.)

const FALLBACK_DELIMITERS = ["\t", ";", "|"];
const INT_RE = /^-?(0|[1-9]\d{0,14})$/;
const FLOAT_RE = /^-?(0|[1-9]\d*)\.\d+$/;
const INVALID_SHEET_CHARS = /[[\]:*?/\\]/g;

export interface CsvTable {
  rows: (string | number | null)[][];
  mismatched: number[]; // line numbers whose cell count differs from the header row
}

// Windows-1252 characters for bytes 0x80-0x9F (other bytes are the same as Latin-1).
// The five bytes Windows-1252 doesn't use are left out.
const CP1252: Record<number, number> = {
  0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x0192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020, 0x87: 0x2021, 0x88: 0x02c6,
  0x89: 0x2030, 0x8a: 0x0160, 0x8b: 0x2039, 0x8c: 0x0152, 0x8e: 0x017d, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c,
  0x94: 0x201d, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014, 0x98: 0x02dc, 0x99: 0x2122, 0x9a: 0x0161, 0x9b: 0x203a,
  0x9c: 0x0153, 0x9e: 0x017e, 0x9f: 0x0178,
};

/** Windows-1252 (older Excel / Windows exports). A file with a byte Windows-1252 doesn't
 *  use is read as Latin-1 instead. (Done by hand: not every TextDecoder knows it.) */
function decodeWindows1252(data: Uint8Array): string {
  const undefinedByte = data.some((b) => b >= 0x80 && b <= 0x9f && !(b in CP1252));
  let out = "";
  for (let i = 0; i < data.length; i += 8192) {
    const chunk = Array.from(data.subarray(i, i + 8192), (b) => (!undefinedByte && b in CP1252 ? CP1252[b] : b));
    out += String.fromCharCode(...chunk);
  }
  return out;
}

/** UTF-16 (with a byte-order mark), UTF-8, or else Windows-1252 (which never fails). */
export function decodeCsv(data: Uint8Array): string {
  if (data[0] === 0xff && data[1] === 0xfe) return new TextDecoder("utf-16le").decode(data);
  if (data[0] === 0xfe && data[1] === 0xff) return new TextDecoder("utf-16be").decode(data);
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(data); // drops a UTF-8 byte-order mark
  } catch {
    return decodeWindows1252(data);
  }
}

/** Comma, unless the header line has no commas (tab / semicolon exports). */
export function detectDelimiter(text: string): string {
  const header = text.split("\n", 1)[0];
  if (!header.includes(",")) {
    for (const d of FALLBACK_DELIMITERS) if (header.includes(d)) return d;
  }
  return ",";
}

/** Plain numbers become numbers; everything else (incl. "007") stays text. */
export function csvCell(value: string): string | number | null {
  const s = value.trim();
  if (INT_RE.test(s) || FLOAT_RE.test(s)) return Number(s) + 0; // + 0 turns -0 into 0
  return value === "" ? null : value;
}

/** A worksheet name from the file name. Excel allows 31 characters, none of []:*?/\,
 *  no apostrophe at either end, and not "History". */
export function sheetTitle(filename: string): string {
  const stem = filename.includes(".") ? filename.slice(0, filename.lastIndexOf(".")) : filename;
  const title = stem.replace(INVALID_SHEET_CHARS, "").trim().slice(0, 31).replace(/^'+|'+$/g, "").trim();
  if (title.toLowerCase() === "history") return `${title} 1`;
  return title || "Sheet1";
}

type Mode = "record" | "field-start" | "field" | "quoted" | "quote-in-quoted" | "eat-newline";
const EOL = null; // end of a line

/** Split text into records of fields: quotes group a field (with "" for a quote inside it),
 *  and a line break inside quotes belongs to the field. Text after a closing quote is
 *  kept (`"ab"c` reads as abc). A blank line is an empty record. Returns each record
 *  with the number of the line it ended on. Same states as Python's csv reader. */
export function parseCsv(text: string, delimiter: string): { fields: string[]; line: number }[] {
  const lines = text.match(/[^\r\n]*(?:\r\n|\r|\n)|[^\r\n]+$/g) ?? [];
  const records: { fields: string[]; line: number }[] = [];
  let fields: string[] = [];
  let field = "";
  let mode: Mode = "record";
  const save = () => { fields.push(field); field = ""; };

  const step = (c: string | null) => {
    const newline = c === "\n" || c === "\r" || c === EOL;
    switch (mode) {
      case "record":
        if (c === EOL) return; // a blank line
        if (c === "\n" || c === "\r") { mode = "eat-newline"; return; }
        mode = "field-start";
      // falls through
      case "field-start":
        if (newline) { save(); mode = c === EOL ? "record" : "eat-newline"; }
        else if (c === '"') mode = "quoted";
        else if (c === delimiter) save();
        else { field += c; mode = "field"; }
        return;
      case "field":
        if (newline) { save(); mode = c === EOL ? "record" : "eat-newline"; }
        else if (c === delimiter) { save(); mode = "field-start"; }
        else field += c;
        return;
      case "quoted":
        if (c === EOL) return; // the field goes on to the next line
        if (c === '"') mode = "quote-in-quoted";
        else field += c;
        return;
      case "quote-in-quoted":
        if (c === '"') { field += c; mode = "quoted"; }
        else if (c === delimiter) { save(); mode = "field-start"; }
        else if (newline) { save(); mode = c === EOL ? "record" : "eat-newline"; }
        else { field += c; mode = "field"; }
        return;
      case "eat-newline":
        if (c === EOL) mode = "record";
        return;
    }
  };

  lines.forEach((line, i) => {
    for (const c of line) step(c);
    step(EOL);
    if (mode === "record") {
      records.push({ fields, line: i + 1 });
      fields = [];
    }
  });
  if (field || (mode as Mode) === "quoted") { // the file ended inside quotes (mode is set in step())
    save();
    records.push({ fields, line: lines.length });
  }
  return records;
}

export function readCsv(data: Uint8Array): CsvTable {
  const text = decodeCsv(data);
  const records = parseCsv(text, detectDelimiter(text));
  const mismatched: number[] = [];
  const headerLen = records.length ? records[0].fields.length : 0;
  records.forEach((r, i) => {
    if (i > 0 && r.fields.length && r.fields.length !== headerLen) mismatched.push(r.line);
  });
  return {
    rows: records.map((r) => r.fields.map((v) => csvCell(v.replace(/\r\n/g, "\n")))),
    mismatched,
  };
}
