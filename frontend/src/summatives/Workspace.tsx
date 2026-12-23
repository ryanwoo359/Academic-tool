// The Summatives workspace: toolbar, "Change scores" bar, status bar and the live grid.
// Changes are worked out straight away in the window (engine/), so the grid updates at once.
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { RefObject } from "react";

import { Icon } from "../components/icons";
import { Popover } from "../components/Popover";
import { useToast } from "../components/ui";
import { DownloadButton } from "../components/DownloadButton";
import { motionReduced, readSetting, writeSetting } from "../desktop";
import { buildDownload, historyDownload } from "../engine/download";
import type { SummativeSession } from "../engine/session";
import { ChangeBar } from "./ChangeBar";
import { Grid } from "./Grid";
import { HistoryPanel } from "./HistoryPanel";
import { QuestionsPanel } from "./QuestionsPanel";
import { SummativeSkeleton } from "./Skeleton";
import {
  BAND_MEANING, bands, bandsText, filterRows, lastRedoable, lastUndoable, orderRows, visibleColumns,
  type Change, type QuestionStatus, type Rank, type SortKey,
} from "./model";
import "./grid.css";

const SORTS: SortKey[] = ["original", "number", "mc_first", "essay_first"];
const UNDO_KEY = /Mac|iPhone|iPad/.test(navigator.platform) ? "⌘Z" : "Ctrl+Z";

type ToolbarSize = "wide" | "medium" | "narrow" | "tiny";

/** How much room the toolbar has (it changes with the window and the sidebar):
 *  wide = one row; medium = view tools on one row, the action icons on the next;
 *  narrow / tiny = the search gets its own row too (tiny also drops the "Sort" label). */
function useToolbarSize(ref: RefObject<HTMLElement>): ToolbarSize {
  const [size, setSize] = useState<ToolbarSize>("wide");
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const measure = () => {
      const w = el.clientWidth;
      setSize(w >= 900 ? "wide" : w >= 600 ? "medium" : w >= 400 ? "narrow" : "tiny");
    };
    measure();
    const observer = new ResizeObserver(measure);
    observer.observe(el);
    return () => observer.disconnect();
  }, [ref]);
  return size;
}

/** After the loading outline: it stays over the sheet while the sheet is first drawn (a big one
 *  takes a moment), then fades away to show it. "leaving" once the sheet is on screen. */
function useOutlineCover(reveal: boolean): "on" | "leaving" | "off" {
  const [phase, setPhase] = useState<"on" | "leaving" | "off">(reveal && !motionReduced() ? "on" : "off");
  useEffect(() => {
    if (phase !== "on") return;
    let t = 0;
    const f = requestAnimationFrame(() => { t = window.setTimeout(() => setPhase("leaving"), 0); }); // after the sheet's first frame
    return () => { cancelAnimationFrame(f); clearTimeout(t); };
  }, [phase]);
  useEffect(() => { if (phase === "leaving") { const t = window.setTimeout(() => setPhase("off"), 450); return () => clearTimeout(t); } }, [phase]);
  return phase;
}

/** How the sheet is arranged: question sort and student order. Kept by the app (App.tsx), so it
 *  stays the same while you visit other tabs; a new upload starts from the original order. */
export interface SummativeView { sort: SortKey; rank: Rank }
export const DEFAULT_VIEW: SummativeView = { sort: "original", rank: "original" };

export function Workspace({ session, onSession, view, onView, reveal = false }: {
  session: SummativeSession;
  reveal?: boolean; // fade in, taking over from the loading outline
  onSession: (s: SummativeSession) => void;
  view: SummativeView;
  onView: (v: SummativeView) => void;
}) {
  const notify = useToast();
  const [hideInfo, setHideInfo] = useState(() => readSetting("hideInfo") === "1");
  // with student info hidden, names stay out of sight: the history and score menu say which row instead
  const state = useMemo(() => session.state({ anonymous: hideInfo }), [session, hideInfo]);
  const hasInfo = state.columns.some((c) => c.hideable);
  // student info is hidden: the history and score menu say which student by ID, and search looks at IDs only
  const anonymous = hasInfo && hideInfo;

  const { sort, rank } = view;
  const setSort = (s: SortKey) => onView({ ...view, sort: s });
  const setRank = useCallback((r: Rank) => onView({ ...view, rank: r }), [view, onView]);
  const [hideEssay, setHideEssay] = useState(() => readSetting("hideEssay") === "1");
  const [search, setSearch] = useState("");
  const toolbarRef = useRef<HTMLDivElement>(null);
  const toolbarSize = useToolbarSize(toolbarRef);

  useEffect(() => writeSetting("hideInfo", hideInfo ? "1" : "0"), [hideInfo]);
  useEffect(() => writeSetting("hideEssay", hideEssay ? "1" : "0"), [hideEssay]);

  /** Apply a change: the file is re-scored and the grid redrawn. A change that can't be
   *  made (or changes nothing) shows why instead. */
  const send = useCallback((change: Change) => {
    try {
      onSession(session.apply(change));
    } catch (e) {
      const message = (e as Error).message;
      notify(message, !message.startsWith("Nothing changed"));
    }
  }, [session, onSession, notify]);

  /** Count a question, make it a bonus, or omit it, and say what the bands are now. */
  const setStatus = useCallback((q: number, status: QuestionStatus) => {
    try {
      const next = session.apply({ mode: "status", q, status });
      onSession(next);
      const what = status === "bonus" ? "is now a bonus question" : status === "omit" ? "is omitted" : "counts again";
      notify(`Q${q} ${what}. Final: ${bandsText(next.state().pass)}`);
    } catch (e) {
      notify((e as Error).message, true);
    }
  }, [session, onSession, notify]);

  const undo = useCallback(() => {
    const e = lastUndoable(state.history);
    if (e) send({ mode: "undo_entry", entry: e.number });
    else notify("Nothing to undo.");
  }, [state, send, notify]);

  const redo = useCallback(() => {
    const e = lastRedoable(state.history);
    if (e) send({ mode: "redo_entry", entry: e.number });
    else notify("Nothing to redo.");
  }, [state, send, notify]);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      const t = e.target as HTMLElement;
      if (t.closest("input, select, textarea")) return;
      if (!(e.metaKey || e.ctrlKey) || e.altKey) return;
      const key = e.key.toLowerCase();
      if (key === "z" && !e.shiftKey) { e.preventDefault(); undo(); }
      else if ((key === "z" && e.shiftKey) || key === "y") { e.preventDefault(); redo(); }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [undo, redo]);

  const columns = useMemo(() => visibleColumns(state, sort, hideInfo, hideEssay), [state, sort, hideInfo, hideEssay]);
  const ordered = useMemo(() => orderRows(state.rows, rank), [state, rank]);
  const rows = useMemo(() => filterRows(ordered, state.columns, search, anonymous), [ordered, state, search, anonymous]);

  const hasEssayText = state.columns.some((c) => c.essayText);
  const infoNames = state.columns.filter((c) => c.hideable).map((c) => String(c.header)).join(", ");
  const studentCount = state.rows.filter((r) => r.final !== null).length;
  const shownStudents = search ? rows.filter((r) => r.final !== null).length : studentCount;
  const edited = state.overrides.length;
  const cover = useOutlineCover(reveal);
  const hiddenCount = (anonymous ? 1 : 0) + (hasEssayText && hideEssay ? 1 : 0);

  return (
    <section className="workspace">
      {cover !== "off" && <div className={`outline-cover${cover === "leaving" ? " leaving" : ""}`}><SummativeSkeleton cover /></div>}
      <div className={`toolbar size-${toolbarSize}`} ref={toolbarRef}>
        <div className="toolbar-group">
          <div className="field">
            <label htmlFor="sortSel">Sort</label>
            <select id="sortSel" value={sort} onChange={(e) => setSort(e.target.value as SortKey)}>
              {SORTS.map((k) => <option key={k} value={k}>{state.sortOptions[k]}</option>)}
            </select>
          </div>
          <label className="search" title={anonymous
            ? "Student info is hidden, so students are found by ID only (type 3 or ID 3). The download always has every student."
            : "Find students by name, StudentID, email or ID (type ID 3 or #3 for that ID only). The download always has every student."}>
            <Icon name="search" />
            <input type="search" placeholder={anonymous ? "Find by ID" : "Find student or ID"} value={search} onChange={(e) => setSearch(e.target.value)}
                   aria-label="Find student" />
          </label>
          {search && <span className="muted tip">Showing {shownStudents} of {studentCount} students</span>}
        </div>
        <div className="toolbar-group actions">
          {(hasInfo || hasEssayText) && (
            <Popover className={`tool-btn menu-btn${hiddenCount ? " active" : ""}`} panelClass="hide-panel" caret
                     label={hiddenCount ? `Hidden columns (${hiddenCount})` : "Hide columns"}
                     button={<><Icon name="hide" />{hiddenCount > 0 && <span className="count">{hiddenCount}</span>}</>}>
              <div className="popover-title">Hide Information</div>
              {hasInfo && (
                <label className="switch" title={`Hides ${infoNames}`}>
                  <input type="checkbox" checked={hideInfo} onChange={(e) => setHideInfo(e.target.checked)} />
                  <span>Student info <small className="muted">({infoNames})</small></span>
                </label>
              )}
              {hasEssayText && (
                <label className="switch" title="Shows only the essay Pts columns">
                  <input type="checkbox" checked={hideEssay} onChange={(e) => setHideEssay(e.target.checked)} />
                  <span>Essay text <small className="muted">(keeps the essay Pts)</small></span>
                </label>
              )}
            </Popover>
          )}
          <Popover className="tool-btn edit-btn" panelClass="change-panel" caret
                   label="Change scores"
                   button={<Icon name="edit" />}>
            <div className="popover-title">Change scores</div>
            <ChangeBar state={state} sort={sort} onApply={send} />
          </Popover>
          <QuestionsPanel state={state} sort={sort} onStatus={setStatus} />
          <HistoryPanel history={state.history} onUndo={(n) => send({ mode: "undo_entry", entry: n })}
                        onRedo={(n) => send({ mode: "redo_entry", entry: n })}
                        download={<DownloadButton secondary label="Download history" make={() => historyDownload(session, { anonymous })}
                                                  title="A separate Excel file listing every change made to the scores" />} />
          <DownloadButton label="Download" make={() => buildDownload(session, { sort, rank, hideInfo, hideEssay })} />
        </div>
      </div>

      <div className="status-bar">
        <div className="legend" aria-label="Score colors">
          <span><i className="swatch s2" />2 FP</span>
          <span><i className="swatch s1" />1 BP</span>
          <span><i className="swatch s0" />0 NP</span>
          <Popover className="chip bands" panelClass="note-panel" align="left" title="Final score bands: how the final score and passing work"
                   button={<>
                     <span className="muted">Final:</span>
                     {bands(state.pass).map((b) => (
                       <span key={b.score}><i className={`swatch s${b.score}`} />{b.label} {b.relation} <b>{b.value}</b></span>
                     ))}

                     <Icon name="info" />
                   </>}>
            <ul className="band-list">
              {bands(state.pass).map((b) => (
                <li key={b.score}><i className={`swatch s${b.score}`} /><span><b>{b.label} {b.relation} {b.value}</b> — {BAND_MEANING[b.score]}</span></li>
              ))}
            </ul>
            <p>{state.pass.note}</p>
          </Popover>
          {state.fixes.length > 0 && (
            <Popover className="chip warn" panelClass="note-panel" align="left" title="Fixed automatically while reading the file"
                     button={<><Icon name="alert" /> {state.fixes.length} automatic fix{state.fixes.length === 1 ? "" : "es"}</>}>
              {state.fixes.map((f) => <p key={f}>{f}</p>)}
            </Popover>
          )}
          <span className="muted tip keys-tip">Click a score, then type 2, 1 or 0 · {UNDO_KEY} undoes</span>
        </div>
        {edited > 0 && (
          <span className="inline">
            <span className="changed-pill">{edited} score{edited === 1 ? "" : "s"} changed by hand</span>
            <button type="button" className="link-btn" onClick={() => send({ mode: "undo_all" })}>Undo all</button>
          </span>
        )}
      </div>

      <Grid state={state} columns={columns} rows={rows} rank={rank} onRank={setRank} onChange={send} anonymous={anonymous} />
    </section>
  );
}
