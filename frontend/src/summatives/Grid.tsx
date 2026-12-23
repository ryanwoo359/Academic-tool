// The sheet: a spreadsheet-style grid.
//  - click a cell (or move with the arrow keys / Tab) to select it
//  - on a score cell, type 2, 1 or 0 to set it (the selection then moves down),
//    Delete / Backspace puts back the original score, Enter opens the score menu
//  - click an essay answer (or press Enter on it) to read all of it in the essay reader
//  - the Final Score header sorts students least -> greatest / greatest -> least / back
//  - the header and the count rows stay in view while scrolling
import { memo, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from "react";
import type { CSSProperties, KeyboardEvent as ReactKeyboardEvent, MouseEvent as ReactMouseEvent } from "react";

import {
  cellKey, editable, formatValue, SCORE_LABEL, SCORES,
  type Change, type Column, type Rank, type Row, type Score, type State,
} from "./model";
import { EssayReader } from "./EssayReader";
import { isEssayMarker, PERCENT_ROW, POINT_BISERIAL_LABEL, SUMMARY_LABELS } from "../engine/summatives";

const COLOR: Record<Score, string> = { 2: "var(--fp)", 1: "var(--bp)", 0: "var(--np)" };
const INK: Record<Score, string> = { 2: "var(--fp-ink)", 1: "var(--bp-ink)", 0: "var(--np-ink)" }; // Excel's classic dark text
const FOOTER_ROW_HEIGHT = 30; // px; matches tfoot td height in grid.css
// the engine's count rows, with the percentages shown inside the count cells instead of rows of their own
const FOOTER_LABELS = [...SUMMARY_LABELS.slice(0, PERCENT_ROW), POINT_BISERIAL_LABEL];

interface Cell { row: number; col: number }

const GridRow = memo(function GridRow({ row, columns, edited, selectedCol }: {
  row: Row;
  columns: Column[];
  edited: Map<string, string>; // "row:col" -> original value, for scores changed by hand
  selectedCol: number | null; // the selected column when this row holds the selection
}) {
  return (
    <tr className={selectedCol !== null ? "has-selection" : undefined}>
      {columns.map((col) => {
        const text = formatValue(row.cells[col.col - 1]);
        const fill = row.fills[col.col - 1];
        const original = edited.get(cellKey(row.row, col.col));
        const canEdit = editable(col, row);
        const cls = [
          canEdit && "pts-edit",
          original !== undefined && "edited",
          fill !== null && "scored",
          col.role === "total" && "total-col",
          col.status === "omit" && "omitted",
          selectedCol === col.col && "selected",
          col.essayText && text && "essay-text",
        ].filter(Boolean).join(" ");
        const title = original !== undefined
          ? `Changed by hand (original: ${original}). Type 2, 1 or 0 to change`
          : canEdit ? "Click, then type 2, 1 or 0"
          : col.essayText && text ? "Click to read the whole answer" : text.length > 40 ? text : undefined;
        return (
          <td key={col.col} data-r={row.row} data-c={col.col} className={cls || undefined} title={title}
              style={fill !== null ? { background: COLOR[fill], color: INK[fill] } : undefined}>
            {text}
          </td>
        );
      })}
    </tr>
  );
});

function HeaderCell({ col, rank, onRank }: { col: Column; rank: Rank; onRank: (r: Rank) => void }) {
  const kind = [col.q !== null && (col.essay ? "essay-col" : "mc-col"),
    col.status === "bonus" && "bonus-col", col.status === "omit" && "omit-col"].filter(Boolean).join(" ");
  return (
    <th className={kind || undefined}>
      {formatValue(col.header)}
      {col.total === "final" && (
        <span className="rank-sort" role="group" aria-label="Sort students by final score">
          {([["asc", "↑", "Least to greatest"], ["desc", "↓", "Greatest to least"]] as const).map(([key, arrow, label]) => (
            <button key={key} type="button" className={rank === key ? "active" : undefined} aria-pressed={rank === key}
                    title={`Sort students by final score: ${label}`} aria-label={label}
                    onClick={() => onRank(rank === key ? "original" : key)}>
              {arrow}
            </button>
          ))}
          {rank !== "original" && (
            <button type="button" className="clear" title="Back to the original student order" onClick={() => onRank("original")}>
              Clear
            </button>
          )}
        </span>
      )}
      {col.q !== null && (col.essay
        ? <span className="tag essay" title="Essay">Essay</span>
        : <span className="tag mc" title="Multiple choice">MC</span>)}
      {col.role === "pts" && col.status === "bonus" && (
        <span className="tag bonus" title="Bonus question: its points count, but it isn't counted toward the pass mark (Bonus / omit)">★</span>
      )}
      {col.role === "pts" && col.status === "omit" && (
        <span className="tag omit" title="Omitted: left out of the final score and the pass mark (Bonus / omit)">⊘</span>
      )}
    </th>
  );
}

function Footer({ columns, state }: { columns: Column[]; state: State }) {
  const byCol = useMemo(() => new Map(state.questions.map((q) => [q.col, q])), [state]);
  const others = columns.filter((c) => c.role === "other");
  const labelCol = (others.find((c) => !c.hideable) ?? others[0])?.col;
  return (
    <tfoot>
      {FOOTER_LABELS.map((label, i) => (
        <tr key={label}>
          {columns.map((col) => {
            const style: CSSProperties = { bottom: (FOOTER_LABELS.length - 1 - i) * FOOTER_ROW_HEIGHT };
            if (col.col === labelCol) return <td key={col.col} className="footer-label" style={style}>{label}</td>;
            const q = byCol.get(col.col);
            if (!q) return <td key={col.col} style={style} />;
            if (i < SCORES.length) {
              const s = SCORES[i];
              const pct = q.percents?.[s];
              return (
                <td key={col.col} className={`scored${q.status === "omit" ? " omitted" : ""}`}
                    style={{ ...style, background: COLOR[s] }}
                    title={pct === undefined ? undefined : `${q.counts[s]} of ${q.scored} (${pct}%)`}>
                  {q.counts[s]}{pct !== undefined && <span className="pct">{pct}%</span>}
                </td>
              );
            }
            return <td key={col.col} style={style}>{q.pointBiserial === null ? "N/A" : q.pointBiserial.toFixed(2)}</td>;
          })}
        </tr>
      ))}
    </tfoot>
  );
}

function CellMenu({ anchor, title, edited, onPick, onClose }: {
  anchor: HTMLElement;
  title: string;
  edited: boolean;
  onPick: (score: Score | "original") => void;
  onClose: () => void;
}) {
  const ref = useRef<HTMLDivElement>(null);
  const [pos, setPos] = useState({ left: 0, top: 0 });

  useLayoutEffect(() => {
    const place = () => {
      const menu = ref.current;
      if (!menu) return;
      const r = anchor.getBoundingClientRect();
      const w = menu.offsetWidth, h = menu.offsetHeight;
      const left = Math.max(8, Math.min(r.left, document.documentElement.clientWidth - w - 8));
      const top = r.bottom + h + 8 > window.innerHeight ? r.top - h - 4 : r.bottom + 4;
      setPos({ left, top });
    };
    place();
    const scroller = anchor.closest(".sheet-scroll");
    scroller?.addEventListener("scroll", place);
    window.addEventListener("resize", place);
    return () => {
      scroller?.removeEventListener("scroll", place);
      window.removeEventListener("resize", place);
    };
  }, [anchor]);

  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      const t = e.target as Node;
      if (!ref.current?.contains(t) && !anchor.contains(t)) onClose();
    };
    document.addEventListener("mousedown", onDown);
    return () => document.removeEventListener("mousedown", onDown);
  }, [anchor, onClose]);

  return (
    <div ref={ref} className="cell-menu" style={{ position: "fixed", left: pos.left, top: pos.top }} role="dialog"
         aria-label={title}>
      <div className="cell-menu-title">{title}</div>
      <div className="cell-menu-buttons">
        {SCORES.map((s) => (
          <button key={s} type="button" className={`s${s}`} onClick={() => onPick(s)} title={`Set to ${s} (key ${s})`}>
            {s} {SCORE_LABEL[s]}
          </button>
        ))}
      </div>
      {edited && (
        <button type="button" className="link-btn" onClick={() => onPick("original")} title="Delete key">
          Back to original
        </button>
      )}
    </div>
  );
}

export function Grid({ state, columns, rows, rank, onRank, onChange, anonymous = false }: {
  state: State;
  columns: Column[];
  rows: Row[];
  rank: Rank;
  onRank: (r: Rank) => void;
  onChange: (change: Change) => void;
  anonymous?: boolean; // student info is hidden: say which row, not who
}) {
  const scroller = useRef<HTMLDivElement>(null);
  const [sel, setSel] = useState<Cell | null>(null);
  const [menuOpen, setMenuOpen] = useState(false);
  const [anchor, setAnchor] = useState<HTMLElement | null>(null);
  const [reading, setReading] = useState(false); // the essay reader is open (it shows the selected essay cell)

  const colById = new Map(columns.map((c) => [c.col, c]));
  const rowById = new Map(rows.map((r) => [r.row, r]));
  const selCol = sel ? colById.get(sel.col) : undefined;
  const selRow = sel ? rowById.get(sel.row) : undefined;
  const selEditable = !!(selCol && selRow && editable(selCol, selRow));
  const edited = useMemo(() => new Map(state.overrides.map((o) => [cellKey(o.row, o.col), o.original])), [state]);
  const selEdited = !!(sel && edited.has(cellKey(sel.row, sel.col)));

  // the essay reader: the selected essay text cell, its question's text columns and Pts column.
  // It's for students' answers only: the row under the header (an answer key, or the
  // "N/A - Essay" marker) is never shown in it, and its Previous / Next (↑ / ↓) step over it.
  const isAnswer = useCallback((r: Row, col: number) => !r.key && !isEssayMarker(formatValue(r.cells[col - 1])), []);
  const readerOpen = reading && !!selCol?.essayText && !!selRow && isAnswer(selRow, selCol.col);
  const students = useMemo(() => (selCol?.essayText ? rows.filter((r) => isAnswer(r, selCol.col)) : rows), [rows, selCol, isAnswer]);
  const readerQ = readerOpen ? (selCol!.q as number) : null;
  const readerPts = readerQ === null ? undefined : columns.find((c) => c.q === readerQ && c.role === "pts");
  const readerKey = readerPts && sel ? cellKey(sel.row, readerPts.col) : "";

  const cellEl = useCallback((c: Cell) =>
    scroller.current?.querySelector<HTMLElement>(`td[data-r="${c.row}"][data-c="${c.col}"]`) ?? null, []);

  // keep the selected cell in view (below the sticky header, above the sticky count rows)
  useLayoutEffect(() => {
    if (!sel) return setAnchor(null);
    const el = cellEl(sel);
    setAnchor(el);
    const box = scroller.current;
    if (!el || !box) return;
    const head = box.querySelector("thead")?.getBoundingClientRect().height ?? 0;
    const foot = box.querySelector("tfoot")?.getBoundingClientRect().height ?? 0;
    const b = box.getBoundingClientRect(), r = el.getBoundingClientRect();
    if (r.top < b.top + head) box.scrollTop -= b.top + head - r.top;
    else if (r.bottom > b.bottom - foot - 12) box.scrollTop += r.bottom - (b.bottom - foot - 12);
    if (r.left < b.left) box.scrollLeft -= b.left - r.left;
    else if (r.right > b.right - 12) box.scrollLeft += r.right - (b.right - 12);
  }, [sel, cellEl]); // only when the selection moves, not when sorting reshuffles the rows

  // the score menu follows its cell when rows are re-sorted or re-drawn
  useLayoutEffect(() => { if (sel) setAnchor(cellEl(sel)); }, [sel, rows, columns, state, cellEl]);

  const closeMenu = useCallback(() => setMenuOpen(false), []);

  /** Score the selected student: the selected Pts cell or, with the essay reader open, the
   *  essay's Pts column (not the text cell). */
  const setScore = (score: Score | "original", advance: boolean) => {
    const target = readerOpen ? readerPts : selCol;
    if (!sel || !target || !selRow || !editable(target, selRow)) return;
    if (score === "original" && !edited.has(cellKey(sel.row, target.col))) return;
    // retyping the score a cell already shows just moves on (no "nothing changed" message)
    const same = score !== "original" && formatValue(selRow.cells[target.col - 1]) === String(score);
    if (!same) onChange({ mode: "cell", q: target.q as number, row: sel.row, score });
    if (advance) move(1, 0);
  };

  const move = (dRow: number, dCol: number) => {
    const list = readerOpen && dRow ? students : rows; // the reader goes from student to student
    if (!list.length || !columns.length) return;
    const ri = sel ? list.findIndex((r) => r.row === sel.row) : -1;
    const ci = sel ? columns.findIndex((c) => c.col === sel.col) : -1;
    const nr = Math.max(0, Math.min(list.length - 1, (ri < 0 ? 0 : ri) + dRow));
    const nc = Math.max(0, Math.min(columns.length - 1, (ci < 0 ? 0 : ci) + dCol));
    setSel({ row: list[nr].row, col: columns[nc].col });
    setMenuOpen(false);
    if (!columns[nc].essayText) setReading(false); // leaving the essay column closes the reader
  };

  const onKeyDown = (e: ReactKeyboardEvent) => {
    if (e.metaKey || e.ctrlKey || e.altKey) return;
    const k = e.key;
    const moves: Record<string, [number, number]> = {
      ArrowDown: [1, 0], ArrowUp: [-1, 0], ArrowRight: [0, 1], ArrowLeft: [0, -1],
    };
    if (moves[k]) { e.preventDefault(); move(...moves[k]); return; }
    if (k === "Tab") { e.preventDefault(); move(0, e.shiftKey ? -1 : 1); return; }
    if (k === "Home") { e.preventDefault(); move(0, -columns.length); return; }
    if (k === "End") { e.preventDefault(); move(0, columns.length); return; }
    if (k === "PageDown") { e.preventDefault(); move(15, 0); return; }
    if (k === "PageUp") { e.preventDefault(); move(-15, 0); return; }
    if (k === "Escape") { if (readerOpen) setReading(false); else if (menuOpen) setMenuOpen(false); else setSel(null); return; }
    if (k === "0" || k === "1" || k === "2") { e.preventDefault(); setScore(Number(k) as Score, true); return; }
    if (k === "Delete" || k === "Backspace") { e.preventDefault(); setScore("original", false); return; }
    if ((k === "Enter" || k === " ") && selEditable) { e.preventDefault(); setMenuOpen((o) => !o); }
    if ((k === "Enter" || k === " ") && selCol?.essayText && selRow && isAnswer(selRow, selCol.col)) { e.preventDefault(); setReading((o) => !o); }
  };

  const onMouseDown = (e: ReactMouseEvent) => {
    const td = (e.target as HTMLElement).closest<HTMLElement>("td[data-r]");
    if (!td) return;
    e.preventDefault(); // keep focus on the grid so the keys work
    scroller.current?.focus({ preventScroll: true });
    const cell = { row: Number(td.dataset.r), col: Number(td.dataset.c) };
    const same = sel && sel.row === cell.row && sel.col === cell.col;
    setSel(cell);
    setMenuOpen(td.classList.contains("pts-edit") ? !(same && menuOpen) : false);
    // a student's essay answer opens the reader; any other cell (an answer key's too) closes it
    const row = rowById.get(cell.row);
    setReading(td.classList.contains("essay-text") && !!row && isAnswer(row, cell.col));
  };

  const who = !sel ? "" : anonymous ? (selRow?.id ? `ID ${selRow.id}` : `Row ${sel.row}`) : selRow?.name || `row ${sel.row}`;

  return (
    <>
      <div ref={scroller} className="sheet-scroll" tabIndex={0} aria-label="Analyzed sheet" role="grid"
           onKeyDown={onKeyDown} onMouseDown={onMouseDown}>
        <table className="summative live">
          <thead>
            <tr>{columns.map((c) => <HeaderCell key={c.col} col={c} rank={rank} onRank={onRank} />)}</tr>
          </thead>
          <tbody>
            {rows.map((r) => (
              <GridRow key={r.row} row={r} columns={columns} edited={edited}
                       selectedCol={sel && sel.row === r.row ? sel.col : null} />
            ))}
            {rows.length === 0 && (
              <tr><td colSpan={columns.length} className="muted empty-rows">No students match that search.</td></tr>
            )}
          </tbody>
          <Footer columns={columns} state={state} />
        </table>
      </div>
      {menuOpen && selEditable && anchor && selCol && (
        <CellMenu anchor={anchor} title={`${formatValue(selCol.header)} — ${who}`} edited={selEdited}
                  onPick={(s) => { setScore(s, false); setMenuOpen(false); }} onClose={closeMenu} />
      )}
      {readerOpen && selRow && readerQ !== null && (
        <EssayReader q={readerQ} row={selRow} who={who}
                     textCols={columns.filter((c) => c.q === readerQ && c.essayText)} ptsCol={readerPts}
                     position={students.findIndex((r) => r.row === selRow.row) + 1} total={students.length}
                     edited={edited.has(readerKey)} original={edited.get(readerKey)}
                     onScore={(s) => setScore(s, false)}
                     onMove={(d) => { move(d, 0); scroller.current?.focus({ preventScroll: true }); }}
                     onClose={() => { setReading(false); scroller.current?.focus({ preventScroll: true }); }}
                     onKeyDown={onKeyDown} />
      )}
    </>
  );
}
