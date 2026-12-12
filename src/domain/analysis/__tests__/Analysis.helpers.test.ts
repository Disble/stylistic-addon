import { describe, expect, it } from "vitest";
import type { Suggestion } from "../../suggestion/Suggestion.types";
import type { AnalysisSnapshot, ChunkAnalysisResult } from "../Analysis.types";
import {
  collectAnalysisSuggestions,
  countDroppedSuggestions,
  countFinishedChunks,
  describeAnalysisFailures,
  describeNoSuggestionsReason,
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
  return { analysisId: "a-1", status: "partial", chunks };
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
