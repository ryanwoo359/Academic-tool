// The Summatives page's outline, shown while a file is analyzed or a big sheet is being drawn:
// the toolbar, the color legend and the grid as gray shapes with a soft shimmer, so the page
// takes its shape at once instead of sitting still. `label` adds a note over the sheet.

// px: student info, then question columns: more than fit, so the outline fills any window (the rest is cut off)
const COLUMNS = [72, 96, 96, 140, 44, ...Array<number>(30).fill(64)];
const ROWS = 40;

export function SummativeSkeleton({ label, cover = false }: { label?: string; cover?: boolean }) {
  return (
    <div className={`workspace skeleton${cover ? " skeleton-cover" : ""}`} role="status" aria-live="polite" aria-label={label ?? "Loading the sheet…"}>
      <div className="toolbar" aria-hidden="true">
        <div className="toolbar-group">
          <i className="sk" style={{ width: 190 }} />
          <i className="sk" style={{ width: 280 }} />
        </div>
        <div className="toolbar-group sk-buttons">
          <i className="sk" style={{ width: 56 }} />
          <i className="sk" style={{ width: 56 }} />
          <i className="sk" style={{ width: 56 }} />
          <i className="sk" style={{ width: 64 }} />
          <i className="sk" style={{ width: 112 }} />
        </div>
      </div>
      <div className="status-bar" aria-hidden="true">
        <div className="legend">
          <i className="sk sk-chip" /><i className="sk sk-chip" /><i className="sk sk-chip" /><i className="sk sk-chip wide" />
        </div>
      </div>
      <div className="sheet-scroll sk-sheet" aria-hidden="true">
        <div className="sk-grid" style={{ gridTemplateColumns: COLUMNS.map((w) => `${w}px`).join(" ") }}>
          {COLUMNS.map((_, c) => <div key={`h${c}`} className="sk-cell sk-head"><i className="sk" /></div>)}
          {Array.from({ length: ROWS }, (_, r) => COLUMNS.map((_, c) => (
            <div key={`${r}-${c}`} className="sk-cell"><i className="sk" style={{ width: `${55 + ((r * 7 + c * 13) % 40)}%` }} /></div>
          )))}
        </div>
        {label && <div className="sk-label"><span className="spinner" aria-hidden="true" />{label}</div>}
      </div>
    </div>
  );
}
