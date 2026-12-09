// "History" pop-over: every change to the scores, each one undoable on its own,
// and the button that downloads the history as its own Excel file.
//
// Each entry is a card: a header strip with the time, the entry number and where it stands,
// then what changed, then short labeled details (question, old -> new score, students).
// Where it stands:
//   In effect  a change that is applied now (green check)        -> Undo
//   Undone     a change that was taken back (grey, struck out)   -> Redo
//   Undo / Redo of #n   the record of taking one back or applying it again (links to #n)
//   Automatic  a fix made while reading the file
// Pointing at a #n link lights up entry #n, so it is clear which change it means.
import { useEffect, useRef, useState, type ReactNode } from "react";

import { Popover } from "../components/Popover";
import { Icon } from "../components/icons";
import { motionReduced } from "../desktop";
import { SCORE_LABEL, scoreText, type HistoryEntry, type Score } from "./model";

type Standing = "active" | "undone" | "undo" | "redo" | "auto";

const standingOf = (e: HistoryEntry): Standing =>
  e.kind === "undo" ? "undo" : e.kind === "redo" ? "redo" : e.automatic ? "auto" : e.undone ? "undone" : "active";

/** The entry this one is tied to: the change an undo / redo acted on, or the undo that took this change back. */
function partnerOf(e: HistoryEntry): number | null {
  if ((e.kind === "undo" || e.kind === "redo") && e.target !== null) return e.target;
  return e.undoneBy;
}
const clockText = (d: Date) => d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
const dayText = (d: Date, now: Date) =>
  d.toDateString() === now.toDateString() ? "" : d.toLocaleDateString([], { month: "short", day: "numeric" });
function agoText(d: Date, now: Date) {
  const s = Math.max(0, Math.round((now.getTime() - d.getTime()) / 1000));
  if (s < 45) return "just now";
  const m = Math.round(s / 60);
  if (m < 60) return `${m} min ago`;
  const h = Math.round(m / 60);
  return h < 24 ? `${h} hr ago` : "";
}

/** A score as a colored chip ("2 FP"); a blank one as a plain "blank" chip. */
function ScoreChip({ score }: { score: Score | null }) {
  return score === null
    ? <span className="score-chip blank">blank</span>
    : <span className={`score-chip s${score}`}>{score} {SCORE_LABEL[score]}</span>;
}

/** What an entry changed, in short labeled pieces: the questions, old -> new score, how many students. */
function Details({ e }: { e: HistoryEntry }) {
  if (!e.changes.length) return null;
  const qs = [...new Set(e.changes.map((c) => c.q))].sort((a, b) => a - b);
  const olds = new Set(e.changes.map((c) => c.old)), news = new Set(e.changes.map((c) => c.new));
  const whole = e.changeCount === e.changes.length; // every change is listed, so "all the same" can be trusted
  const n = e.changeCount;
  return (
    <div className="entry-details">
      <span className="detail">
        <span className="detail-label">{qs.length === 1 ? "Question" : "Questions"}</span>
        {qs.slice(0, 4).map((q) => <span key={q} className="q-chip">Q{q}</span>)}
        {qs.length > 4 && <span className="muted">+{qs.length - 4}</span>}
      </span>
      {whole && news.size === 1 && (
        <span className="detail">
          <span className="detail-label">Score</span>
          {olds.size === 1 && <><ScoreChip score={[...olds][0]} /><span className="arrow" aria-label="to">→</span></>}
          <ScoreChip score={[...news][0]} />
        </span>
      )}
      {n > 1 && ( /* one student is already named in the description */
        <span className="detail"><span className="detail-label">Students</span><b>{n}</b></span>
      )}
    </div>
  );
}

export function HistoryPanel({ history, onUndo, onRedo, download }: {
  history: HistoryEntry[];
  onUndo: (entry: number) => void;
  onRedo: (entry: number) => void;
  download: ReactNode; // the "Download history" button
}) {
  const n = history.length;
  const list = useRef<HTMLOListElement>(null);
  const [pointed, setPointed] = useState<number | null>(null); // the entry a #n link under the mouse refers to
  const [flash, setFlash] = useState<number | null>(null);
  const [now, setNow] = useState(() => new Date()); // for "2 min ago", refreshed while the list is open
  useEffect(() => { const t = window.setInterval(() => setNow(new Date()), 30000); return () => window.clearInterval(t); }, []);
  const active = history.filter((e) => standingOf(e) === "active").length;
  const undone = history.filter((e) => standingOf(e) === "undone").length;

  const jump = (num: number) => {
    const el = list.current?.querySelector<HTMLElement>(`[data-entry="${num}"]`);
    el?.scrollIntoView({ block: "nearest", behavior: motionReduced() ? "auto" : "smooth" });
    setFlash(num);
    window.setTimeout(() => setFlash((f) => (f === num ? null : f)), 1200);
  };
  const ref = (num: number) => (
    <button type="button" className="entry-ref" onClick={() => jump(num)} title={`Show #${num}`}
            onMouseEnter={() => setPointed(num)} onMouseLeave={() => setPointed(null)}
            onFocus={() => setPointed(num)} onBlur={() => setPointed(null)}>#{num}</button>
  );

  return (
    <Popover className="tool-btn" panelClass="history-body" caret
             label={`Change history (${n} ${n === 1 ? "entry" : "entries"})`} hint="Every change to the scores; undo any one of them"
             button={<><Icon name="clock" /><span className="count">{n}</span></>}>
      <div className="history-top">
        <div>
          <div className="history-title">Change history</div>
          {n > 0 && (
            <div className="history-summary">
              <span className="dot active" />{active} in effect
              {undone > 0 && <><span className="dot undone" />{undone} undone</>}
            </div>
          )}
        </div>
        {download}
      </div>
      {n === 0 ? (
        <p className="muted history-empty">
          No changes yet. Every change to the scores is listed here, and can be downloaded as a separate Excel file.
        </p>
      ) : (
        <ol className="history-list" ref={list}>
          {history.map((e) => {
            const s = standingOf(e);
            const linked = e.number === pointed;
            const target = partnerOf(e);
            const when = new Date(e.at);
            return (
              <li key={e.number} data-entry={e.number}
                  className={`entry ${s}${linked ? " linked" : ""}${flash === e.number ? " flash" : ""}`}>
                {/* when, which entry, and where it stands */}
                <div className="entry-top">
                  <span className="entry-time" title={e.time}>
                    <Icon name="clock" />
                    <b>{clockText(when)}</b>
                    {dayText(when, now) && <span>{dayText(when, now)}</span>}
                    {agoText(when, now) && <span className="ago">· {agoText(when, now)}</span>}
                  </span>
                  <span className="history-num">#{e.number}</span>
                  <span className="entry-state">
                    {s === "active" && <span className="state-pill active"><Icon name="check" />In effect</span>}
                    {s === "undone" && <span className="state-pill undone"><Icon name="close" />Undone{target !== null && <> by {ref(target)}</>}</span>}
                    {s === "undo" && <span className="state-pill record"><Icon name="undo" />Undo</span>}
                    {s === "redo" && <span className="state-pill record"><Icon name="redo" />Redo</span>}
                    {s === "auto" && <span className="state-pill auto"><Icon name="alert" />Automatic</span>}
                  </span>
                </div>
                <div className="entry-body">
                  <div className="entry-main">
                    <div className="entry-action">
                      {s === "undo" && <span className="record-of">Took back {target !== null && ref(target)}: </span>}
                      {s === "redo" && <span className="record-of">Applied {target !== null && ref(target)} again: </span>}
                      <span className="entry-what">{e.subject}</span>
                    </div>
                    <Details e={e} />
                    {e.changeCount > 1 && (
                      <details className="history-changes">
                        <summary>Show students</summary>
                        <ul>
                          {e.changes.map((c, i) => (
                            <li key={i}>Q{c.q} — {c.student}: {scoreText(c.old)} → <b>{scoreText(c.new)}</b></li>
                          ))}
                          {e.changeCount > e.changes.length && (
                            <li className="muted">…and {e.changeCount - e.changes.length} more (see the downloaded change history)</li>
                          )}
                        </ul>
                      </details>
                    )}
                  </div>
                  {(e.canUndo || e.canRedo) && (
                    <button type="button" className={`btn secondary entry-btn ${e.canUndo ? "undo" : "redo"}`}
                            title={e.canUndo ? "Undo this change only (later changes stay)" : "Apply this change again"}
                            onClick={() => (e.canUndo ? onUndo(e.number) : onRedo(e.number))}>
                      <Icon name={e.canUndo ? "undo" : "redo"} />{e.canUndo ? "Undo" : "Redo"}
                    </button>
                  )}
                </div>
              </li>
            );
          })}
        </ol>
      )}
    </Popover>
  );
}
