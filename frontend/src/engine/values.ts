// Cell values, and how they read as text.
//
// A sheet is read into plain values: numbers, text, true/false, dates, or null for
// an empty cell. Formulas are kept as their text with a leading "=" (e.g. "=SUM(B2:F2)").

export type CellValue = string | number | boolean | Date | null;

/** Empty: no value, or "" (spaces count as filled). */
export function isEmpty(v: CellValue): boolean {
  return v === null || v === "";
}

/** Blank: no value, or text that is only spaces. */
export function isBlank(v: CellValue): boolean {
  return v === null || (typeof v === "string" && v.trim() === "");
}

const pad = (n: number, width = 2) => String(n).padStart(width, "0");

/** "2024-01-05 13:30:00". Excel dates have no time zone, so they're read as UTC. */
export function dateText(d: Date): string {
  return `${d.getUTCFullYear()}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())} ` +
    `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`;
}

/** A value as text, as it reads in the sheet ("2" not "2.0"; "" for empty). Not trimmed. */
export function valueText(v: CellValue): string {
  if (v === null) return "";
  if (typeof v === "boolean") return v ? "True" : "False";
  if (v instanceof Date) return dateText(v);
  return String(v);
}

/** How a value reads to a person: like valueText, without spaces at the ends. */
export function display(v: CellValue): string {
  return valueText(v).trim();
}

const NUMBER_TEXT = /^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/;

/** 0, 1 or 2 if the cell holds one of those scores (as a number or as text), else null. */
export function toScore(v: CellValue): 0 | 1 | 2 | null {
  if (v === null || typeof v === "boolean" || v instanceof Date) return null;
  let n: number;
  if (typeof v === "number") n = v;
  else {
    const s = v.trim();
    if (!NUMBER_TEXT.test(s)) return null;
    n = Number(s);
  }
  return n === 0 || n === 1 || n === 2 ? n : null;
}

/** Round to `digits` decimals. Exact halves go to the even digit (0.125 -> 0.12, "banker's rounding"). */
export function roundTo(x: number, digits: number): number {
  const scale = 10 ** digits;
  const n = Math.floor(x * scale);
  // x is exactly halfway between n and n + 1 only when (2n + 1) / (2 * 10^digits) is a binary fraction
  if ((2 * n + 1) % 5 ** digits === 0 && x === (2 * n + 1) / (2 * scale)) {
    return (n % 2 === 0 ? n : n + 1) / scale;
  }
  return Number(x.toFixed(digits));
}

/** Column number -> letters: 1 -> "A", 28 -> "AB". */
export function columnLetter(col: number): string {
  let s = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/** Letters -> column number: "A" -> 1, "AB" -> 28. */
export function columnIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** Lower-case a header and drop spaces, underscores and dashes: "Student ID" -> "studentid". */
export function normalizeHeader(v: CellValue): string {
  return valueText(v).replace(/[\s_-]/g, "").toLowerCase();
}

/** Number of characters as a person counts them (an emoji is one). */
export function charCount(s: string): number {
  return Array.from(s).length;
}
