import { describe, expect, it } from "vitest";
import type { Suggestion } from "../../suggestion/Suggestion.types";
import type { AnalysisSnapshot, ChunkAnalysisResult } from "../Analysis.types";
import {
  collectAnalysisSuggestions,
  countDroppedSuggestions,
  countFinishedChunks,
  describeAnalysisFailures,
  describeNoSuggestionsReason,
  isSameAnalysisProgressView,
  toAnalysisProgressView,
} from "../Analysis.helpers";

/** Builds a suggestion fixture identified by `id`. */
function suggestion(id: string): Suggestion {
  return {
    id,
    context: "ctx",
    anchor: "a",
    suggestedText: "b",
    justification: "why",
    category: "Estilo",
    severity: "low",
    type: "track-change",
  };
}

/** Builds a chunk result, overridable per test. */
function chunk(
  chunkIndex: number,
  overrides: Partial<ChunkAnalysisResult> = {}
): ChunkAnalysisResult {
  return { chunkIndex, status: "completed", suggestions: [], dropped: 0, ...overrides };
}

/** Wraps chunk results in an analysis snapshot. */
function snapshotOf(...chunks: ChunkAnalysisResult[]): AnalysisSnapshot {
  return { analysisId: "a-1", status: "partial", chunks, progress: null, profile: "unchanged" };
}

describe("collectAnalysisSuggestions", () => {
  it("returns suggestions in chunk order regardless of the received order", () => {
    const snapshot = snapshotOf(
      chunk(1, { suggestions: [suggestion("second")] }),
      chunk(0, { suggestions: [suggestion("first")] })
    );

    expect(collectAnalysisSuggestions(snapshot).map((entry) => entry.id)).toEqual([
      "first",
      "second",
    ]);
  });
});

describe("describeAnalysisFailures", () => {
  it("prefixes failures with the chunk position when there are several chunks", () => {
    const snapshot = snapshotOf(
      chunk(1, { status: "failed", error: "timeout" }),
      chunk(0),
      chunk(2, { status: "failed" })
    );

    expect(describeAnalysisFailures(snapshot)).toEqual([
      "Fragmento 2: timeout",
      "Fragmento 3: el backend no informó la causa",
    ]);
  });

  it("returns the bare cause when the analysis has a single chunk", () => {
    expect(
      describeAnalysisFailures(snapshotOf(chunk(0, { status: "failed", error: "boom" })))
    ).toEqual(["boom"]);
  });
});

describe("countFinishedChunks", () => {
  it("counts only chunks that reached a terminal status", () => {
    const snapshot = snapshotOf(
      chunk(0, { status: "queued" }),
      chunk(1, { status: "running" }),
      chunk(2, { status: "failed" }),
      chunk(3)
    );

    expect(countFinishedChunks(snapshot)).toBe(2);
  });
});

describe("countDroppedSuggestions", () => {
  it("sums the dropped suggestions of every chunk", () => {
    expect(
      countDroppedSuggestions(snapshotOf(chunk(0, { dropped: 2 }), chunk(1, { dropped: 3 })))
    ).toBe(5);
  });
});

describe("describeNoSuggestionsReason", () => {
  it("lists the failures when there are some", () => {
    expect(describeNoSuggestionsReason(["a", "b"])).toBe("El análisis falló: a · b");
  });

  it("explains that nothing was found when nothing failed", () => {
    expect(describeNoSuggestionsReason([])).toBe("No se encontraron sugerencias editoriales.");
  });
});

describe("toAnalysisProgressView", () => {
  it("carries the progress and the profile status of the snapshot", () => {
    const view = toAnalysisProgressView({
      ...snapshotOf(),
      progress: { pass: "instructions", section: "reading" },
      profile: "pending",
    });

    expect(view).toEqual({
      progress: { pass: "instructions", section: "reading" },
      profile: "pending",
    });
  });
});

describe("isSameAnalysisProgressView", () => {
  const reading = {
    progress: { pass: "correction", section: "reading" },
    profile: "unchanged",
  } as const;

  it("is true for views with the same pass, section and profile", () => {
    expect(
      isSameAnalysisProgressView(
        { ...reading, profile: "pending" },
        { progress: { ...reading.progress }, profile: "pending" }
      )
    ).toBe(true);
    expect(
      isSameAnalysisProgressView(
        { progress: null, profile: "unchanged" },
        { progress: null, profile: "unchanged" }
      )
    ).toBe(true);
  });

  it("is false when the section, the pass, the presence of progress or the profile differs", () => {
    expect(
      isSameAnalysisProgressView(reading, {
        progress: { pass: "correction", section: "writing" },
        profile: "unchanged",
      })
    ).toBe(false);
    expect(
      isSameAnalysisProgressView(reading, {
        progress: { pass: "instructions", section: "reading" },
        profile: "unchanged",
      })
    ).toBe(false);
    expect(isSameAnalysisProgressView(reading, { progress: null, profile: "unchanged" })).toBe(
      false
    );
    expect(isSameAnalysisProgressView({ progress: null, profile: "unchanged" }, reading)).toBe(
      false
    );
    expect(
      isSameAnalysisProgressView(
        { progress: null, profile: "unchanged" },
        { progress: null, profile: "failed" }
      )
    ).toBe(false);
  });
});
