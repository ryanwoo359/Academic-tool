// The Statistics page's numbers, worked out from the engine's real output for a sample sheet.
import { describe, expect, it } from "vitest";

import fixture from "./fixtures/sample-state.json";
import type { State } from "./model";
import { bandOf, examStats, statNumber, statPercent } from "./stats";

const state = fixture as unknown as State; // finals 4.5, 3, 2, 4.5, 0.5, 4; pass mark 3.5, BP up to 4.5

describe("exam statistics", () => {
  it("covers every student and leaves out the answer key", () => {
    const s = examStats(state);
    expect(s.students).toBe(6);
    expect(s.questions).toBe(5);
    expect(s.mean).toBeCloseTo(18.5 / 6);
    expect(s.median).toBe(3.5);
    expect([s.highest, s.lowest]).toEqual([4.5, 0.5]);
  });

  it("counts Full Pass and Borderline Passing as passed", () => {
    const s = examStats(state);
    expect(s.bands).toEqual({ 2: 0, 1: 3, 0: 3 });
    expect(s.passed).toBe(3);
    expect(s.passRate).toBe(0.5);
  });

  it("puts a final score in the right band at the edges", () => {
    expect(bandOf(3.4, state.pass)).toBe(0);
    expect(bandOf(3.5, state.pass)).toBe(1);
    expect(bandOf(4.5, state.pass)).toBe(1);
    expect(bandOf(5, state.pass)).toBe(2);
  });

  it("has nothing to average with no students", () => {
    const s = examStats({ ...state, rows: state.rows.filter((r) => r.key) });
    expect([s.students, s.mean, s.median, s.passRate]).toEqual([0, null, null, null]);
    expect(statNumber(s.mean)).toBe("–");
  });

  it("shows numbers with at most one decimal", () => {
    expect([statNumber(3.0833), statNumber(4), statPercent(0.8333)]).toEqual(["3.1", "4", "83%"]);
  });
});
