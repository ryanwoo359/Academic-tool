// Statistics: overview cards for the whole exam loaded in Summatives (every student, whatever
// the grid's search shows). Worked out from the same state the grid draws, so scores changed
// by hand, bonus / omitted questions and undo all show here too. Laid out in sections so
// charts can be added below the overview later.
import { useMemo } from "react";

import { Dropzone, CompactUpload } from "../components/Upload";
import { Alert, PageHead } from "../components/ui";
import type { SummativeSession } from "../engine/session";
import { BAND_MEANING, bands, SCORE_LABEL, SCORES, type Score } from "./model";
import { examStats, statNumber, statPercent, type ExamStats } from "./stats";

function StatCard({ label, value, detail }: { label: string; value: string; detail?: string }) {
  return (
    <div className="stat-card">
      <span className="stat-label">{label}</span>
      <span className="stat-value">{value}</span>
      {detail && <span className="stat-detail">{detail}</span>}
    </div>
  );
}

/** Students in each final score band: one tall bar split FP / BP / NP, and the count
 *  in each below it (also the bar's legend, in the same order). */
function BandBreakdown({ stats, pass }: { stats: ExamStats; pass: Parameters<typeof bands>[0] }) {
  const rule = Object.fromEntries(bands(pass).map((b) => [b.score, b.relation === "=" ? b.value : `${b.relation} ${b.value}`])) as Record<Score, string>;
  const parts = SCORES.map((s) => ({
    score: s,
    count: stats.bands[s],
    share: stats.students ? stats.bands[s] / stats.students : 0,
    name: `${BAND_MEANING[s]} (${SCORE_LABEL[s]})`,
  }));
  const describe = (p: (typeof parts)[number]) => `${p.name}: ${p.count} ${p.count === 1 ? "student" : "students"}, ${statPercent(p.share)}`;
  return (
    <section className="stat-card stat-wide" aria-labelledby="bands-title">
      <span className="stat-label" id="bands-title">Students by final score band</span>
      <div className="band-bar" role="img" aria-label={parts.map(describe).join("; ")}>
        {parts.filter((p) => p.count > 0).map((p) => (
          <div key={p.score} className={`band-part s${p.score}`} style={{ flexGrow: p.count }} title={describe(p)}>
            <span>{statPercent(p.share)}</span>
          </div>
        ))}
      </div>
      <ul className="band-groups">
        {parts.map((p) => (
          <li key={p.score} className={`band-group s${p.score}`}>
            <span className="band-name"><i className={`swatch s${p.score}`} />{p.name}</span>
            <span className="band-count">{p.count} <span>{p.count === 1 ? "student" : "students"}</span></span>
            <span className="stat-detail">{statPercent(p.share)} of the class · final {rule[p.score]}</span>
          </li>
        ))}
      </ul>
    </section>
  );
}

function Overview({ session }: { session: SummativeSession }) {
  const state = useMemo(() => session.state(), [session]);
  const s = useMemo(() => examStats(state), [state]);
  const counted = [
    `${s.questions} ${s.questions === 1 ? "question" : "questions"} counted`,
    s.bonus ? `${s.bonus} bonus` : "",
    s.omitted ? `${s.omitted} omitted` : "",
  ].filter(Boolean).join(" · ");
  const ofMax = s.mean !== null && s.questions ? ` (${statPercent(s.mean / s.questions)})` : "";
  return (
    <>
      <section className="stats-section" aria-labelledby="overview-title">
        <h2 id="overview-title">Overview</h2>
        <div className="stat-grid">
          <StatCard label="Students" value={String(s.students)} detail={counted} />
          <StatCard label="Average final score" value={statNumber(s.mean)}
                    detail={`out of ${s.questions}${ofMax} · median ${statNumber(s.median)}`} />
          <StatCard label="Students passed" value={`${s.passed} of ${s.students}`}
                    detail={`${statPercent(s.passRate)} · pass mark ${s.passMark} or higher`} />
          <StatCard label="Score range" value={s.students ? `${statNumber(s.lowest)}–${statNumber(s.highest)}` : "–"}
                    detail={`standard deviation ${statNumber(s.spread)}`} />
          <BandBreakdown stats={s} pass={state.pass} />
        </div>
      </section>
      <p className="stats-note muted">{state.pass.note}</p>
    </>
  );
}

export function StatisticsPage({ session, busy, error, accept, onFile }: {
  session: SummativeSession | null;
  busy: boolean;
  error?: string;
  accept: string;
  onFile: (file: File) => void;
}) {
  return (
    <>
      <PageHead title="Statistics"
                intro={session ? <>Every student in the exam open in Summatives, with your changes.</>
                               : <>Upload an exam in Summatives, or here, to see its average, pass rate and score bands.</>}>
        {session && <CompactUpload accept={accept} busy={busy} onFile={onFile} name={session.sourceName} />}
      </PageHead>
      {!session && <Dropzone accept={accept} busy={busy} onFile={onFile} hint="Excel (.xlsx, .xlsm)" busyLabel="Analyzing…" />}
      {error && <Alert>{error}</Alert>}
      {session && <Overview session={session} />}
    </>
  );
}
