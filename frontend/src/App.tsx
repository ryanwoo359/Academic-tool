// The app: sidebar + the current page. Each tool keeps its loaded file while you
// switch pages. Files are read and worked on here in the window; nothing is sent anywhere.
import { useCallback, useEffect, useState } from "react";

import { Sidebar, type Page } from "./components/Sidebar";
import { ToastProvider } from "./components/ui";
import { cleanUpload, type FormativeResult } from "./engine/formatives";
import { SummativeSession } from "./engine/session";
import { FormativesPage } from "./formatives/FormativesPage";
import { SettingsPage } from "./settings/SettingsPage";
import { StatisticsPage } from "./summatives/StatisticsPage";
import { SummativesPage } from "./summatives/SummativesPage";
import { DEFAULT_VIEW, type SummativeView } from "./summatives/Workspace";

const MAX_UPLOAD_BYTES = 50 * 1024 * 1024; // 50 MB
export type Tool = "summatives" | "formatives";
const ACCEPTS: Record<Tool, string[]> = { summatives: [".xlsx", ".xlsm"], formatives: [".xlsx", ".xlsm", ".csv"] };

/** The tool a page's uploads and drops go to: Statistics shows the Summatives file. */
const TOOL_OF: Record<Page, Tool | null> = { summatives: "summatives", statistics: "summatives", formatives: "formatives", settings: null };

function pageFromHash(): Page {
  const h = location.hash.replace(/^#\/?/, "");
  return Object.prototype.hasOwnProperty.call(TOOL_OF, h) ? (h as Page) : "summatives";
}

/** Why a file can't be used by a tool, or null when it can. */
function checkFile(tool: Tool, file: File): string | null {
  const name = file.name.toLowerCase();
  if (!ACCEPTS[tool].some((ext) => name.endsWith(ext))) {
    return tool === "summatives" ? "Please choose an Excel file (.xlsx or .xlsm)." : "Please choose an Excel or CSV file (.xlsx, .xlsm or .csv).";
  }
  if (file.size > MAX_UPLOAD_BYTES) return "That file is larger than 50 MB.";
  return null;
}

/** Let the browser draw the "Analyzing…" state before the (synchronous) work starts. */
const nextPaint = () => new Promise<void>((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));

export function App() {
  const [page, setPage] = useState<Page>(pageFromHash);
  const [summative, setSummative] = useState<SummativeSession | null>(null);
  const [formative, setFormative] = useState<FormativeResult | null>(null);
  const [summativeView, setSummativeView] = useState<SummativeView>(DEFAULT_VIEW); // kept across tabs
  const [errors, setErrors] = useState<Partial<Record<Tool, string>>>({});
  const [busy, setBusy] = useState(false);
  const [dragging, setDragging] = useState(false);

  useEffect(() => {
    const onHash = () => setPage(pageFromHash());
    window.addEventListener("hashchange", onHash);
    return () => window.removeEventListener("hashchange", onHash);
  }, []);

  const openFile = useCallback(async (tool: Tool, file: File) => {
    if (busy) return;
    const problem = checkFile(tool, file);
    setErrors((e) => ({ ...e, [tool]: problem ?? undefined }));
    if (problem) return;
    setBusy(true);
    try {
      await nextPaint();
      const data = new Uint8Array(await file.arrayBuffer());
      if (tool === "summatives") {
        setSummative(await SummativeSession.open(file.name, data));
        setSummativeView(DEFAULT_VIEW); // a new file starts in its original order
      }
      else setFormative(await cleanUpload(data, file.name));
    } catch (e) {
      setErrors((errs) => ({ ...errs, [tool]: `Could not process file: ${(e as Error).message}` }));
    } finally {
      setBusy(false);
    }
  }, [busy]);

  const loaded = (page === "summatives" && (!!summative || busy)) || (page === "formatives" && !!formative); // busy: the outline fills the window too
  // The page-wide states the stylesheet uses: a sheet fills the window, a file is being dragged / read.
  useEffect(() => {
    const body = document.body.classList;
    body.toggle("fit-sheet", loaded);
    body.toggle("uploading", busy);
    body.toggle("dragging", dragging);
  }, [loaded, busy, dragging]);

  // Drop a file anywhere on the window: it goes to the tool that's showing.
  useEffect(() => {
    let depth = 0;
    const hasFiles = (e: DragEvent) => !!e.dataTransfer && Array.from(e.dataTransfer.types).includes("Files");
    const onEnter = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      depth += 1;
      setDragging(true);
    };
    const onOver = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault(); // without this the window would open the file itself
      if (e.dataTransfer) e.dataTransfer.dropEffect = TOOL_OF[page] ? "copy" : "none";
    };
    const onLeave = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      depth = Math.max(0, depth - 1);
      if (!depth) setDragging(false);
    };
    const onDrop = (e: DragEvent) => {
      if (!hasFiles(e)) return;
      e.preventDefault();
      depth = 0;
      setDragging(false);
      const file = e.dataTransfer?.files[0];
      const tool = TOOL_OF[page];
      if (file && tool) void openFile(tool, file);
    };
    document.addEventListener("dragenter", onEnter);
    document.addEventListener("dragover", onOver);
    document.addEventListener("dragleave", onLeave);
    document.addEventListener("drop", onDrop);
    return () => {
      document.removeEventListener("dragenter", onEnter);
      document.removeEventListener("dragover", onOver);
      document.removeEventListener("dragleave", onLeave);
      document.removeEventListener("drop", onDrop);
    };
  }, [page, openFile]);

  return (
    <ToastProvider>
      <div className="layout">
        <Sidebar current={page} />
        <main>
          {page === "summatives" && (
            <SummativesPage session={summative} onSession={setSummative} view={summativeView} onView={setSummativeView} busy={busy} error={errors.summatives}
                            accept={ACCEPTS.summatives.join(",")} onFile={(f) => void openFile("summatives", f)} />
          )}
          {page === "statistics" && <StatisticsPage session={summative} busy={busy} error={errors.summatives} accept={ACCEPTS.summatives.join(",")}
                                                    onFile={(f) => void openFile("summatives", f)} />}
          {page === "formatives" && (
            <FormativesPage result={formative} busy={busy} error={errors.formatives}
                            accept={ACCEPTS.formatives.join(",")} onFile={(f) => void openFile("formatives", f)} />
          )}
          {page === "settings" && <SettingsPage />}
        </main>
      </div>
      {TOOL_OF[page] && <div className="drop-overlay" aria-hidden="true"><div>Drop to upload</div></div>}
    </ToastProvider>
  );
}
