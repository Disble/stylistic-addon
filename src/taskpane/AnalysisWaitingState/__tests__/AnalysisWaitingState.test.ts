import { describe, expect, it } from "vitest";
import type { AnalysisProgress } from "../../../domain/analysis/Analysis.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import {
  beginAnalysisWaiting,
  enterAnalysisLocating,
  recordAnalysisView,
  recordDocumentTitle,
  recordSuggestionMarking,
} from "../AnalysisWaitingState.helpers";

/** Builds a suggestion of the given category for the marking events. */
function suggestion(id: string, category: string): Suggestion {
  return {
    id,
    context: "ctx",
    anchor: "anchor",
    suggestedText: "text",
    justification: "why",
    category,
    severity: "low",
    type: "track-change",
  };
}

describe("AnalysisWaitingState", () => {
  it("starts analyzing, with nothing reported by the hub yet", () => {
    expect(beginAnalysisWaiting()).toEqual({
      stage: "analyzing",
      analysis: null,
      sawInstructions: false,
      sectionStartedAtMs: {},
      marking: null,
      documentTitle: null,
    });
  });

  it("keeps the document title Word reported, whatever stage the wait is in", () => {
    const next = recordDocumentTitle(enterAnalysisLocating(beginAnalysisWaiting()), "Mi novela");

    expect(next.documentTitle).toBe("Mi novela");
    expect(next.stage).toBe("locating");
  });

  it("keeps a hub that reports no progress as a view without sections", () => {
    const next = recordAnalysisView(
      beginAnalysisWaiting(),
      { progress: null, profile: "unchanged" },
      500
    );

    expect(next.analysis).toEqual({ progress: null, profile: "unchanged" });
    expect(next.sectionStartedAtMs).toEqual({});
    expect(next.sawInstructions).toBe(false);
  });

  it("stamps the moment each section of a pass starts, once", () => {
    let state = beginAnalysisWaiting();
    state = recordAnalysisView(
      state,
      { progress: { pass: "correction", section: "reading" }, profile: "unchanged" },
      100
    );
    state = recordAnalysisView(
      state,
      { progress: { pass: "correction", section: "reading" }, profile: "unchanged" },
      400
    );
    state = recordAnalysisView(
      state,
      { progress: { pass: "correction", section: "writing" }, profile: "unchanged" },
      900
    );

    expect(state.sectionStartedAtMs).toEqual({ reading: 100, writing: 900 });
  });

  it("restarts the section clocks when the pass changes and remembers the instructions pass", () => {
    let state = beginAnalysisWaiting();
    state = recordAnalysisView(
      state,
      { progress: { pass: "instructions", section: "checking" }, profile: "unchanged" },
      100
    );
    expect(state.sawInstructions).toBe(true);

    state = recordAnalysisView(
      state,
      { progress: { pass: "correction", section: "reading" }, profile: "unchanged" },
      700
    );

    expect(state.sectionStartedAtMs).toEqual({ reading: 700 });
    expect(state.sawInstructions).toBe(true);
  });

  it("keeps the last known pass when the hub reports a pass this add-in does not know", () => {
    let state = beginAnalysisWaiting();
    state = recordAnalysisView(
      state,
      { progress: { pass: "instructions", section: "writing" }, profile: "unchanged" },
      100
    );
    const unknown = { pass: "summary", section: "reading" } as unknown as AnalysisProgress;
    state = recordAnalysisView(state, { progress: unknown, profile: "updated" }, 500);

    expect(state.analysis).toEqual({
      progress: { pass: "instructions", section: "writing" },
      profile: "updated",
    });
    expect(state.sectionStartedAtMs).toEqual({ writing: 100 });
  });

  it("keeps the section clocks while the hub reports no running part", () => {
    let state = beginAnalysisWaiting();
    state = recordAnalysisView(
      state,
      { progress: { pass: "correction", section: "writing" }, profile: "unchanged" },
      100
    );
    state = recordAnalysisView(state, { progress: null, profile: "pending" }, 800);

    expect(state.sectionStartedAtMs).toEqual({ writing: 100 });
    expect(state.analysis).toEqual({ progress: null, profile: "pending" });
  });

  it("moves to locating once marking starts and to marking with the first suggestion", () => {
    const locating = enterAnalysisLocating(beginAnalysisWaiting());
    expect(locating.stage).toBe("locating");

    const first = recordSuggestionMarking(locating, {
      suggestion: suggestion("a", "Estilo"),
      position: 1,
      total: 2,
    });
    expect(first.stage).toBe("marking");
    expect(first.marking?.markedCategories).toEqual([]);
    expect(first.marking?.current.suggestion.id).toBe("a");
  });

  it("counts a suggestion as marked once the next one starts", () => {
    let state = enterAnalysisLocating(beginAnalysisWaiting());
    state = recordSuggestionMarking(state, {
      suggestion: suggestion("a", "Estilo"),
      position: 1,
      total: 3,
    });
    state = recordSuggestionMarking(state, {
      suggestion: suggestion("b", "Léxico"),
      position: 2,
      total: 3,
    });
    state = recordSuggestionMarking(state, {
      suggestion: suggestion("c", "Estilo"),
      position: 3,
      total: 3,
    });

    expect(state.marking?.markedCategories).toEqual(["Estilo", "Léxico"]);
    expect(state.marking?.current.position).toBe(3);
  });
});
