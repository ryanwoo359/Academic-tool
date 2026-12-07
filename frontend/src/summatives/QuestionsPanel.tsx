// "Bonus / omit" pop-over: each question counts as usual, is a bonus, or is left out.
//   Counts  toward the pass mark and the final score
//   Bonus   its points count in the final score, but it isn't counted toward the pass mark
//   Omit    left out of the final score, the totals and the pass mark
import { Icon } from "../components/icons";
import { Popover } from "../components/Popover";
import { bands, questionsInViewOrder, type QuestionStatus, type SortKey, type State } from "./model";

const CHOICES: { status: QuestionStatus; label: string; title: string }[] = [
  { status: "count", label: "Counts", title: "Counts toward the pass mark and the final score" },
  { status: "bonus", label: "★ Bonus", title: "Its points count in the final score, but it isn't counted toward the pass mark" },
  { status: "omit", label: "⊘ Omit", title: "Left out: not in the final score, the totals or the pass mark" },
];

export function QuestionsPanel({ state, sort, onStatus }: {
  state: State;
  sort: SortKey;
  onStatus: (q: number, status: QuestionStatus) => void;
}) {
  const questions = questionsInViewOrder(state, sort); // in the order the columns are shown
  const { bonus, omitted, questions: counted } = state.pass;
  const summary = [bonus.length && `★ ${bonus.length}`, omitted.length && `⊘ ${omitted.length}`].filter(Boolean).join(" · ");

  return (
    <Popover className="tool-btn edit-btn questions-btn" panelClass="questions-panel" caret
             title="Make questions bonus questions, or leave them out"
             button={<><Icon name="star" /><span className="btn-text">Bonus / omit</span>
               {summary && <span className="count">{summary}</span>}</>}>
      <div className="popover-title">Bonus and omitted questions</div>
      <p className="muted questions-help">
        <b>Bonus</b>: its points count, but it isn't counted toward the pass mark. <b>Omit</b>: left out completely.
      </p>
      <p className="questions-bands">
        {counted} question{counted === 1 ? "" : "s"} count · {bands(state.pass).map((b) => (
          <span key={b.score} className={`band s${b.score}`}>{b.label} {b.relation} {b.value}</span>
        ))}
      </p>
      <ul className="questions-list">
        {questions.map((q) => (
          <li key={q.q} className={`status-${q.status}`}>
            <span className="questions-name">Q{q.q} <span className={`tag ${q.essay ? "essay" : "mc"}`}>{q.essay ? "Essay" : "MC"}</span></span>
            <span className="segmented" role="radiogroup" aria-label={`Q${q.q}`}>
              {CHOICES.map((c) => (
                <button key={c.status} type="button" role="radio" aria-checked={q.status === c.status} title={c.title}
                        className={`seg-${c.status}${q.status === c.status ? " on" : ""}`}
                        onClick={() => { if (q.status !== c.status) onStatus(q.q, c.status); }}>
                  {c.label}
                </button>
              ))}
            </span>
          </li>
        ))}
      </ul>
    </Popover>
  );
}
