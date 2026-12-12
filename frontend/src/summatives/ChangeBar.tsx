// "Change scores" form (in a pop-over): one question for everyone, or for everyone who gave a certain answer.
import { useEffect, useMemo, useState } from "react";
import type { FormEvent } from "react";

import { questionsInViewOrder, type Change, type Score, type SortKey, type State } from "./model";

type Mode = "column" | "answer";

export function ChangeBar({ state, sort, onApply }: {
  state: State;
  sort: SortKey;
  onApply: (change: Change) => void;
}) {
  const questions = useMemo(() => questionsInViewOrder(state, sort), [state, sort]);

  const [qNum, setQNum] = useState<number | null>(questions[0]?.q ?? null);
  const [score, setScore] = useState<Score | "original">(2);
  const [mode, setMode] = useState<Mode>("column");
  const [answer, setAnswer] = useState("");

  const q = questions.find((x) => x.q === qNum) ?? questions[0];
  const byAnswer = !!q && q.answers.length > 0;
  const useAnswer = mode === "answer" && byAnswer;

  // pick a valid answer whenever the question (or its answers) change
  useEffect(() => {
    if (q && !q.answers.some(([a]) => a === answer)) setAnswer(q.answers[0]?.[0] ?? "");
  }, [q, answer]);

  if (!q) return null;
  const affected = useAnswer ? q.answers.find(([a]) => a === answer)?.[1] ?? 0 : q.scored;

  const apply = (e: FormEvent) => {
    e.preventDefault();
    onApply(useAnswer ? { mode: "answer", q: q.q, answer, score } : { mode: "column", q: q.q, score });
  };

  return (
    <form className="change-form" onSubmit={apply}>
      <label htmlFor="changeQ">Question</label>
      <select id="changeQ" value={q.q} onChange={(e) => setQNum(Number(e.target.value))}>
        {questions.map((x) => <option key={x.q} value={x.q}>Q{x.q}{x.essay ? " (essay)" : ""}{x.status === "bonus" ? " (bonus)" : x.status === "omit" ? " (omitted)" : ""}</option>)}
      </select>
      <label htmlFor="changeTo">Set to</label>
      <select id="changeTo" value={String(score)} onChange={(e) => setScore(e.target.value === "original" ? "original" : Number(e.target.value) as Score)}>
        <option value="2">2 – FP (full credit)</option>
        <option value="1">1 – BP</option>
        <option value="0">0 – NP</option>
        <option value="original">Original score</option>
      </select>
      <label htmlFor="changeFor">For</label>
      <select id="changeFor" value={useAnswer ? "answer" : "column"} onChange={(e) => setMode(e.target.value as Mode)}>
        <option value="column">Everyone</option>
        <option value="answer" disabled={!byAnswer}>
          {byAnswer ? "Students who answered…" : "Students who answered… (essay / no answers)"}
        </option>
      </select>
      {/* the Answer row slides open when "Students who answered…" is picked, so the window grows smoothly */}
      <div className={`change-reveal${useAnswer ? " open" : ""}`}>
        <div className="change-row">
          <label htmlFor="changeAnswer">Answer</label>
          <select id="changeAnswer" className="answer-select" value={answer} onChange={(e) => setAnswer(e.target.value)} disabled={!useAnswer}>
            {q.answers.map(([a, n]) => (
              <option key={a} value={a}>{(a.length > 60 ? a.slice(0, 57) + "…" : a) + `  (${n})`}</option>
            ))}
          </select>
        </div>
      </div>
      <div className="change-actions">
        <small className="muted">Affects {affected} student{affected === 1 ? "" : "s"}</small>
        <button type="submit">Apply</button>
      </div>
    </form>
  );
}
