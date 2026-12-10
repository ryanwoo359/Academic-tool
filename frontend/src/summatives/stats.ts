// Statistics for the whole exam (the Statistics page), worked out from the same data the
// Summatives grid shows, so they follow every change: scores changed by hand, bonus and
// omitted questions, undo. Always every student, whatever the grid's search shows.

import { finalBand } from "../engine/summatives";
import type { Score, State } from "./model";

export interface ExamStats {
  students: number; // students with a final score (answer-key rows left out)
  questions: number; // questions that count toward the pass mark
  bonus: number;
  omitted: number;
  mean: number | null;
  median: number | null;
  highest: number | null;
  lowest: number | null;
  spread: number | null; // standard deviation of the final scores (of this group of students)
  passMark: number;
  bands: Record<Score, number>; // students in FP (2), BP (1), NP (0)
  passed: number; // FP + BP: Full Pass and Borderline Passing both pass
  passRate: number | null; // 0-1
}

/** Which band a final score is in (the engine's rule, the same one the Passed column uses). */
export const bandOf = (final: number, pass: State["pass"]): Score => finalBand(final, pass.mark);

export function examStats(state: State): ExamStats {
  const finals = state.rows.filter((r) => !r.key && r.final !== null).map((r) => r.final as number);
  const n = finals.length;
  const sorted = [...finals].sort((a, b) => a - b);
  const mean = n ? finals.reduce((t, f) => t + f, 0) / n : null;
  const median = !n ? null : n % 2 ? sorted[(n - 1) / 2] : (sorted[n / 2 - 1] + sorted[n / 2]) / 2;
  const spread = mean === null ? null : Math.sqrt(finals.reduce((t, f) => t + (f - mean) ** 2, 0) / n);
  const bands: Record<Score, number> = { 2: 0, 1: 0, 0: 0 };
  finals.forEach((f) => { bands[bandOf(f, state.pass)] += 1; });
  const passed = bands[2] + bands[1];
  return {
    students: n,
    questions: state.pass.questions,
    bonus: state.pass.bonus.length,
    omitted: state.pass.omitted.length,
    mean, median, spread,
    highest: n ? sorted[n - 1] : null,
    lowest: n ? sorted[0] : null,
    passMark: state.pass.mark,
    bands, passed,
    passRate: n ? passed / n : null,
  };
}

/** A number as shown on a card: at most one decimal, none when it's whole (17.8, 18). */
export function statNumber(v: number | null): string {
  if (v === null) return "–";
  return String(Math.round(v * 10) / 10);
}

/** A share as a whole percent ("84%"). */
export const statPercent = (share: number | null) => (share === null ? "–" : `${Math.round(share * 100)}%`);
