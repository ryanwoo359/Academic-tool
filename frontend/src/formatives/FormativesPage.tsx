// Formatives: turn exported responses into a clean, readable Excel file, with a preview.
import { useEffect, useRef, useState } from "react";

import { DownloadButton } from "../components/DownloadButton";
import { CompactUpload, Dropzone } from "../components/Upload";
import { Icon } from "../components/icons";
import { Alert, PageHead } from "../components/ui";
import { readSetting, writeSetting } from "../desktop";
import { previewColPx, type FormativeResult } from "../engine/formatives";

const REMOVED = ["ID", "SectionIDs", "SectionNames", "Submitted", "ElapsedTime", "Attempt", "ItemID", "ItemType"];

function About() {
  return (
    <section className="about" aria-label="What this tool does">
      <ul className="about-list">
        <li>
          <span className="about-icon"><Icon name="formatives" /></span>
          <div><b>Converts CSV to Excel</b><span>Excel files are cleaned in place; CSVs become a new workbook.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="code" /></span>
          <div><b>Strips leftover HTML and garbled characters</b><span>Tags like &lt;p&gt; and &amp;nbsp; are removed from every cell.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="columns" /></span>
          <div><b>Drops columns you don't need</b><span className="chips">{REMOVED.map((c) => <code key={c}>{c}</code>)}</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="merge" /></span>
          <div><b>Combines split columns</b><span>When a header appears twice and each row's answer is in one of them, they become one column.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="wrap" /></span>
          <div><b>Wraps and sizes the text</b><span>Long responses are wrapped, top-aligned and fitted to sensible column widths.</span></div>
        </li>
      </ul>
    </section>
  );
}

const plural = (n: number, one: string, many = `${one}s`) => (n === 1 ? one : many);
const firstTen = (list: number[]) => list.slice(0, 10).join(", ") + (list.length > 10 ? ", …" : "");
type HeaderSize = "full" | "2" | "1";

function Results({ result }: { result: FormativeResult }) {
  const [headerSize, setHeaderSize] = useState<HeaderSize>(() => {
    const v = readSetting("formativesHeaderSize");
    return v === "full" || v === "1" ? v : "2";
  });
  const [expandAll, setExpandAll] = useState(() => readSetting("formativesExpandAll") === "1");
  const [expanded, setExpanded] = useState<ReadonlySet<number>>(new Set());
  const scroller = useRef<HTMLDivElement>(null);

  // With "Full text", a long header scrolls inside its own cell. Over a header, a sideways
  // swipe always moves the table (a trackpad swipe is never perfectly flat, and the header
  // would otherwise catch it), and scrolling down moves the table once the header is at its end.
  useEffect(() => {
    const box = scroller.current;
    if (!box) return;
    const onWheel = (e: WheelEvent) => {
      const head = (e.target as Element | null)?.closest?.(".head") as HTMLElement | null;
      if (!head || head.scrollHeight <= head.clientHeight) return; // not a scrolling header: nothing to do
      const unit = e.deltaMode === 1 ? 16 : e.deltaMode === 2 ? box.clientHeight : 1; // lines / pages -> pixels
      if (Math.abs(e.deltaX) > Math.abs(e.deltaY)) {
        box.scrollLeft += e.deltaX * unit;
        e.preventDefault();
        return;
      }
      const atEnd = e.deltaY > 0 ? head.scrollTop + head.clientHeight >= head.scrollHeight - 1 : head.scrollTop <= 0;
      if (atEnd) {
        box.scrollTop += e.deltaY * unit;
        e.preventDefault();
      }
    };
    box.addEventListener("wheel", onWheel, { passive: false });
    return () => box.removeEventListener("wheel", onWheel);
  }, []);
  useEffect(() => writeSetting("formativesHeaderSize", headerSize), [headerSize]);
  useEffect(() => writeSetting("formativesExpandAll", expandAll ? "1" : "0"), [expandAll]);

  const [header = [], ...body] = result.rows;
  const colPx = previewColPx(result.widths);
  const tableWidth = colPx.reduce((a, b) => a + b, 0);
  const manySheets = result.checks.length > 1;
  const bad = result.mismatched;

  const toggle = (i: number) => {
    if (String(window.getSelection?.() ?? "")) return; // don't toggle while selecting text
    setExpanded((s) => {
      const next = new Set(s);
      if (next.has(i)) next.delete(i);
      else next.add(i);
      return next;
    });
  };

  const tableClass = ["formative", `head-${headerSize}`, expandAll && "expand-all"].filter(Boolean).join(" ");

  return (
    <section className="workspace">
      <div className="toolbar">
        {/* the three numbers to check at a glance */}
        <ul className="stats">
          <li className="stat">
            <span className="stat-icon"><Icon name="grid" /></span>
            <span className="stat-body">
              <span className="stat-num"><b>{Math.max(0, result.rows.length - 1)}</b> × <b>{header.length}</b></span>
              <span className="stat-label">rows × columns</span>
            </span>
          </li>
          <li className="stat stat-cleaned">
            <span className="stat-icon"><Icon name="sparkle" /></span>
            <span className="stat-body">
              <span className="stat-num"><b>{result.cleaned}</b></span>
              <span className="stat-label">{plural(result.cleaned, "cell")} cleaned</span>
            </span>
          </li>
          {result.checks.map((c) => (
            <li key={c.sheet} className={`stat ${c.after + c.emptied === c.before ? "stat-ok" : "stat-warn"}`}
                title={c.emptied > 0 ? `${c.emptied} ${plural(c.emptied, "cell")} only had tags or spaces, so ${plural(c.emptied, "it is", "they are")} now empty` : undefined}>
              <span className="stat-icon"><Icon name={c.after + c.emptied === c.before ? "check" : "alert"} /></span>
              <span className="stat-body">
                <span className="stat-num"><b>{c.after}</b> <span className="of">of {c.before}</span></span>
                <span className="stat-label">
                  {manySheets && `${c.sheet}: `}filled cells kept
                  {c.emptied > 0 && <small> · {c.emptied} only had tags/spaces</small>}
                </span>
              </span>
            </li>
          ))}
        </ul>
        <div className="toolbar-group downloads">
          <DownloadButton label="Download Excel" make={() => ({ name: result.name, data: result.data })} />
        </div>
      </div>

      {bad.length > 0 && (
        <Alert>
          {bad.length} {plural(bad.length, "line")} in the CSV ({firstTen(bad)}) {plural(bad.length, "has", "have")} a different
          number of cells than the header row. That usually means a response contains a comma but isn't wrapped in double
          quotes in the original CSV, so those rows may not line up. Excel would split them the same way.
        </Alert>
      )}

      {result.merged.filter((m) => m.conflicts.length).map((m) => (
        <p className="note" key={`${m.sheet}:${m.header}`}>
          <b>{m.header}</b> appeared {m.count} times and some rows had different values in more than one of those columns
          (Excel {plural(m.conflicts.length, "row")} {firstTen(m.conflicts)}{manySheets && ` on ${m.sheet}`}).
          Nothing was dropped: those values are kept one under the other in the combined column. Please check them.
        </p>
      ))}

      <div className="status-bar">
        <div className="toolbar-group">
          <div className="field">
            <label htmlFor="headerSize">Headers</label>
            <select id="headerSize" value={headerSize} onChange={(e) => setHeaderSize(e.target.value as HeaderSize)}>
              <option value="full">Full text</option>
              <option value="2">2 lines</option>
              <option value="1">1 line</option>
            </select>
          </div>
          <label className="switch">
            <input type="checkbox" id="expandAll" checked={expandAll} onChange={(e) => setExpandAll(e.target.checked)} />
            <span>Expand all rows</span>
          </label>
          <span className="muted tip">Click a row to see all of it</span>
        </div>
        {result.merged.length > 0 && (
          <p className="combined muted" title="These headers appeared more than once, with each row's value in one of the columns. They were combined into one column.">
            Combined: {result.merged.map((m) => <code key={`${m.sheet}:${m.header}`}>{manySheets && `${m.sheet}: `}{m.header} ×{m.count}</code>)}
          </p>
        )}
      </div>

      <div className="sheet-scroll" ref={scroller} tabIndex={0} aria-label="Cleaned sheet preview">
        {header.length === 0 ? (
          <p className="muted empty-rows">Nothing is left in the first sheet after cleaning.</p>
        ) : (
          <table className={tableClass} style={{ width: tableWidth }}>
            <colgroup>{colPx.map((px, i) => <col key={i} style={{ width: px }} />)}</colgroup>
            <thead><tr>{header.map((v, i) => <th key={i} title={v}><div className="head">{v}</div></th>)}</tr></thead>
            <tbody>
              {body.map((r, i) => (
                <tr key={i} className={expanded.has(i) ? "expanded" : undefined} onClick={() => toggle(i)}>
                  {r.map((v, j) => <td key={j}><div className="cell">{v}</div></td>)}
                </tr>
              ))}
            </tbody>
          </table>
        )}
      </div>
    </section>
  );
}

export function FormativesPage({ result, busy, error, accept, onFile }: {
  result: FormativeResult | null;
  busy: boolean;
  error?: string;
  accept: string;
  onFile: (file: File) => void;
}) {
  return (
    <>
      <PageHead title="Formatives" intro="Turn exported responses into a clean, readable Excel file.">
        {result && <CompactUpload accept={accept} busy={busy} onFile={onFile} name={result.sourceName} />}
      </PageHead>
      {!result && <Dropzone accept={accept} busy={busy} onFile={onFile} hint="Excel or CSV (.xlsx, .xlsm, .csv)" busyLabel="Cleaning…" />}
      {error && <Alert>{error}</Alert>}
      {result ? <Results key={result.id} result={result} /> : <About />}
    </>
  );
}
