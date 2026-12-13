import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { PipelineEventEmitter } from "../../domain/pipeline/PipelineEvents";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import { createAnalysisWaitingObserver } from "../TaskpaneAnalysisHandlers/TaskpaneAnalysisHandlers.helpers";
import {
  beginTaskpaneAnalysisWaiting,
  getTaskpaneShellState,
  resetTaskpaneShellState,
} from "../TaskpaneShellStore";

/** A suggestion to report as being marked. */
const SUGGESTION: Suggestion = {
  id: "s1",
  context: "ctx",
  anchor: "anchor",
  suggestedText: "text",
  justification: "why",
  category: "estilo",
  severity: "low",
  type: "track-change",
};

describe("analysis waiting wiring", () => {
  beforeEach(() => {
    vi.useFakeTimers();
    vi.setSystemTime(10_000);
    resetTaskpaneShellState();
  });

  afterEach(() => {
    vi.useRealTimers();
    resetTaskpaneShellState();
  });

  /** Subscribes the waiting observer to a fresh emitter, as the analyze handler does. */
  function subscribed(): PipelineEventEmitter {
    beginTaskpaneAnalysisWaiting();
    const emitter = new PipelineEventEmitter();
    emitter.subscribe(createAnalysisWaitingObserver());
    return emitter;
  }

  it("starts a wait stamped with the clock, with nothing reported yet", () => {
    subscribed();

    expect(getTaskpaneShellState().waiting).toMatchObject({
      stage: "analyzing",
      startedAtMs: 10_000,
      analysis: null,
      marking: null,
    });
  });

  it("keeps the analysis views the pipeline emits while it polls", () => {
    const emitter = subscribed();
    vi.setSystemTime(12_000);

    emitter.emitAnalysisProgress({
      progress: { pass: "instructions", section: "reading" },
      profile: "unchanged",
    });

    const { waiting } = getTaskpaneShellState();
    expect(waiting.analysis).toEqual({
      progress: { pass: "instructions", section: "reading" },
      profile: "unchanged",
    });
    expect(waiting.sectionStartedAtMs).toEqual({ reading: 12_000 });
    expect(waiting.sawInstructions).toBe(true);
  });

  it("keeps the document title the pipeline names", () => {
    const emitter = subscribed();

    emitter.emitDocumentTitle("Segundo Arco");

    expect(getTaskpaneShellState().waiting.documentTitle).toBe("Segundo Arco");
  });

  it("moves to locating when applying starts and ignores the other phases", () => {
    const emitter = subscribed();

    emitter.emitPhaseStart("analyzing", "Analizando documento...");
    expect(getTaskpaneShellState().waiting.stage).toBe("analyzing");

    emitter.emitPhaseStart("applying", "Marcando sugerencias en el documento...");
    expect(getTaskpaneShellState().waiting.stage).toBe("locating");
  });

  it("follows each suggestion Word marks", () => {
    const emitter = subscribed();
    emitter.emitPhaseStart("applying", "Marcando...");

    emitter.emitSuggestionMarking({ suggestion: SUGGESTION, position: 1, total: 2 });
    emitter.emitSuggestionMarking({
      suggestion: { ...SUGGESTION, id: "s2", category: "léxico" },
      position: 2,
      total: 2,
    });

    const { waiting } = getTaskpaneShellState();
    expect(waiting.stage).toBe("marking");
    expect(waiting.marking?.current.position).toBe(2);
    expect(waiting.marking?.markedCategories).toEqual(["estilo"]);
  });

  it("starts the next wait from scratch", () => {
    const emitter = subscribed();
    emitter.emitSuggestionMarking({ suggestion: SUGGESTION, position: 1, total: 1 });

    vi.setSystemTime(20_000);
    beginTaskpaneAnalysisWaiting();

    expect(getTaskpaneShellState().waiting).toMatchObject({
      stage: "analyzing",
      startedAtMs: 20_000,
      marking: null,
    });
  });
});
