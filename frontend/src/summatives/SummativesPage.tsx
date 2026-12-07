// Summatives: upload a sheet of "Q# Pts" scores, then work on it in the live grid.
import { CompactUpload, Dropzone } from "../components/Upload";
import { Icon } from "../components/icons";
import { Alert, PageHead } from "../components/ui";
import type { SummativeSession } from "../engine/session";
import { Workspace, type SummativeView } from "./Workspace";

function About() {
  return (
    <section className="about" aria-label="What this tool does">
      <ul className="about-list">
        <li>
          <span className="about-icon"><span className="swatch s2" /><span className="swatch s1" /><span className="swatch s0" /></span>
          <div><b>Color-codes every score column</b><span>2 = FP green, 1 = BP yellow, 0 = NP red, with 2/1/0 counts under each column.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="sort" /></span>
          <div><b>Sorts questions</b><span>Tags each question as multiple choice or essay and sorts them by number or type.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="edit" /></span>
          <div><b>Adjusts scores by hand</b><span>Change one student, a whole question, or everyone with a given answer. Every change is logged and can be undone.</span></div>
        </li>
        <li>
          <span className="about-icon"><Icon name="hide" /></span>
          <div><b>Hides student info</b><span>Leave out names, IDs, emails or essay text in the downloaded file.</span></div>
        </li>
      </ul>
    </section>
  );
}

export function SummativesPage({ session, onSession, view, onView, busy, error, accept, onFile }: {
  session: SummativeSession | null;
  onSession: (s: SummativeSession) => void;
  view: SummativeView;
  onView: (v: SummativeView) => void;
  busy: boolean;
  error?: string;
  accept: string;
  onFile: (file: File) => void;
}) {
  return (
    <>
      <PageHead title="Summatives"
                intro={session ? undefined : <>Color-code and count <b>Q# Pts</b> scores, total each student's final score, and adjust scores by hand.</>}>
        {session && <CompactUpload accept={accept} busy={busy} onFile={onFile} name={session.sourceName} />}
      </PageHead>
      {!session && <Dropzone accept={accept} busy={busy} onFile={onFile} hint="Excel (.xlsx, .xlsm)" busyLabel="Analyzing…" />}
      {error && <Alert>{error}</Alert>}
      {session ? <Workspace key={session.id} session={session} onSession={onSession} view={view} onView={onView} /> : <About />}
    </>
  );
}
