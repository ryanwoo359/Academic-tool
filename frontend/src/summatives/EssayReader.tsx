// Essay reader: the full text of one student's essay answer, beside the grid.
// Opens when an essay text cell is clicked (or Enter is pressed on one) and follows the
// selection: ↑ / ↓ (or Previous / Next) go to the next student, 2 / 1 / 0 score the
// question's Pts cell for this student, Esc closes it. It never shows a hidden column.
import type { KeyboardEvent as ReactKeyboardEvent, MouseEvent as ReactMouseEvent } from "react";

import { Icon } from "../components/icons";
import { formatValue, SCORE_LABEL, SCORES, type Column, type Row, type Score } from "./model";

export function EssayReader({ q, row, textCols, ptsCol, who, position, total, edited, original, onScore, onMove, onClose, onKeyDown }: {
  q: number;
  row: Row; // a student (the reader never shows an answer key row)
  textCols: Column[]; // the question's text columns on screen (answer, feedback...)
  ptsCol: Column | undefined;
  who: string; // the student's name, or "ID 3" while student info is hidden
  position: number; // 1-based place of this row in the current order
  total: number;
  edited: boolean; // this student's score for the question was changed by hand
  original: string | undefined;
  onScore: (score: Score | "original") => void;
  onMove: (delta: number) => void;
  onClose: () => void;
  onKeyDown: (e: ReactKeyboardEvent) => void;
}) {
  const current = ptsCol ? formatValue(row.cells[ptsCol.col - 1]) : "";
  const canScore = !!ptsCol;
  // buttons keep the keyboard on the grid, so ↑ / ↓ / 2 / 1 / 0 keep working after a click
  const keepFocus = (e: ReactMouseEvent) => { if ((e.target as HTMLElement).closest("button")) e.preventDefault(); };

  return (
    <aside className="essay-reader" role="dialog" aria-label={`Q${q} essay: ${who}`} tabIndex={-1}
           onMouseDown={keepFocus} onKeyDown={onKeyDown}>
      <header className="reader-head">
        <div className="reader-title">
          <span className="tag essay">Essay</span>
          <b>Q{q}</b>
          {/* the student's name is on their grade card; with no card the title says whose answer it is */}
          {!canScore && <span className="reader-who">{who}</span>}
        </div>
        <button type="button" className="icon-btn" onClick={onClose} title="Close (Esc)" aria-label="Close the essay reader">
          <Icon name="close" />
        </button>
      </header>

      <nav className="reader-nav" aria-label="Students">
        <button type="button" className="btn secondary" onClick={() => onMove(-1)} disabled={position <= 1} title="Previous student (↑)">
          <Icon name="chevron" className="up" /> Previous
        </button>
        <span className="muted">Student {position} of {total}</span>
        <button type="button" className="btn secondary" onClick={() => onMove(1)} disabled={position >= total} title="Next student (↓)">
          Next <Icon name="chevron" />
        </button>
      </nav>

      {/* This student's page: their grade for the question, then their answer. The key starts
          each student at the top. */}
      <div className="reader-body" key={position}>
        {canScore && (
          <section className="reader-grade" aria-label={`${who}'s Q${q} score`}>
            <div className="reader-grade-head">
              <span className="reader-grade-who">{who}</span>
              <span className="reader-label">
                Q{q} score{edited && <span className="reader-edited" title={`Changed by hand (original: ${original})`}> · changed</span>}
              </span>
            </div>
            <div className="reader-score-buttons" role="radiogroup" aria-label={`${who}'s Q${q} score`}>
              {SCORES.map((s) => (
                <button key={s} type="button" role="radio" aria-checked={current === String(s)}
                        className={`s${s}${current === String(s) ? " on" : ""}`}
                        onClick={() => onScore(s)} title={`Set to ${s} (key ${s})`}>
                  {s} {SCORE_LABEL[s]}
                </button>
              ))}
            </div>
            {edited && <button type="button" className="link-btn" onClick={() => onScore("original")}>Back to original ({original})</button>}
          </section>
        )}
        {textCols.map((c) => {
          const text = formatValue(row.cells[c.col - 1]);
          return (
            <section key={c.col} className="reader-section">
              <h3 title={formatValue(c.header)}>{c.role === "feedback" ? "Grader feedback" : c.role === "answer" ? "Answer" : formatValue(c.header)}</h3>
              {text ? <p className="reader-text">{text}</p> : <p className="reader-empty">No text</p>}
            </section>
          );
        })}
      </div>
    </aside>
  );
}
