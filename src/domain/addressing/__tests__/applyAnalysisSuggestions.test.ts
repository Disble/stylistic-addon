import { describe, expect, it, vi } from "vitest";

import type { ApplySuggestionsResult } from "../../DocumentApplication.types";
import type { ProgressCallback, SuggestionMarkingCallback } from "../../pipeline/PipelineEvents";
import type { IDocumentPort } from "../../ports";
import type { Suggestion } from "../../suggestion/Suggestion.types";
import { applyAnalysisSuggestions } from "../applyAnalysisSuggestions";
import type { DocumentSnapshot } from "../DocumentSnapshot.types";

/** Builds a suggestion fixture, overridable per test. */
function suggestion(overrides: Partial<Suggestion> & Pick<Suggestion, "id">): Suggestion {
  return {
    context: "",
    anchor: "",
    suggestedText: "ahí",
    justification: "why",
    category: "Estilo",
    severity: "low",
    type: "track-change",
    ...overrides,
  };
}

/** Document snapshot fixture the suggestions are addressed against. */
const snapshot: DocumentSnapshot = {
  paragraphs: [{ key: "p0", text: "Hola mundo", indented: false, pendingChanges: false }],
};

/** Builds the result the document port reports after applying suggestions. */
function portResult(overrides: Partial<ApplySuggestionsResult> = {}): ApplySuggestionsResult {
  return {
    successCount: 1,
    failedSuggestions: [],
    pendingAfter: {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    },
    documentState: "pending-review",
    trackChangesActivatedForBatch: true,
    pendingComments: [{ suggestionId: "ok", tag: "tag", content: "[Estilo]\nwhy" }],
    ...overrides,
  };
}

/** Builds a document port stub whose apply call resolves to the given result. */
function portReturning(result: ApplySuggestionsResult) {
  return { applySuggestions: vi.fn<IDocumentPort["applySuggestions"]>().mockResolvedValue(result) };
}

/** Suggestion fixture whose anchor the document can place. */
const placed = suggestion({ id: "ok", context: "Hola mundo", anchor: "mundo" });
/** Suggestion fixture whose anchor the document does not contain. */
const refused = suggestion({ id: "refused", context: "no está", anchor: "no" });

describe("applyAnalysisSuggestions", () => {
  it("hands the port only the addressed suggestions, with the snapshot and the progress callback", async () => {
    const port = portReturning(portResult());
    const onProgress: ProgressCallback = vi.fn();

    await applyAnalysisSuggestions(port, snapshot, [refused, placed], onProgress);

    expect(port.applySuggestions).toHaveBeenCalledExactlyOnceWith(
      [
        {
          suggestion: placed,
          address: { paragraphKey: "p0", offset: 5, length: 5 },
          targetText: "mundo",
        },
      ],
      snapshot,
      onProgress,
      undefined
    );
  });

  it("hands the port the marking callback next to the progress callback", async () => {
    const port = portReturning(portResult());
    const onProgress: ProgressCallback = vi.fn();
    const onMarking: SuggestionMarkingCallback = vi.fn();

    await applyAnalysisSuggestions(port, snapshot, [placed], onProgress, onMarking);

    expect(port.applySuggestions).toHaveBeenCalledExactlyOnceWith(
      expect.any(Array),
      snapshot,
      onProgress,
      onMarking
    );
  });

  it("calls the port with no progress callback when none is given", async () => {
    const port = portReturning(portResult());

    await applyAnalysisSuggestions(port, snapshot, [placed]);

    expect(port.applySuggestions).toHaveBeenCalledExactlyOnceWith(
      expect.any(Array),
      snapshot,
      undefined,
      undefined
    );
  });

  it("lists the refusals before the failures of the document", async () => {
    const documentFailure = {
      suggestion: placed,
      reason: "paragraph-changed" as const,
      message: "El párrafo cambió. Vuelve a analizarlo.",
    };
    const port = portReturning(
      portResult({ successCount: 0, failedSuggestions: [documentFailure] })
    );

    const result = await applyAnalysisSuggestions(port, snapshot, [placed, refused]);

    expect(result.failedSuggestions).toEqual([
      {
        suggestion: refused,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      },
      documentFailure,
    ]);
  });

  it("passes the rest of the port's result through", async () => {
    const fromPort = portResult({ successCount: 3 });
    const port = portReturning(fromPort);

    const result = await applyAnalysisSuggestions(port, snapshot, [placed, refused]);

    expect(result).toEqual({
      ...fromPort,
      failedSuggestions: [expect.objectContaining({ suggestion: refused })],
    });
  });

  it("still calls the port when every suggestion is refused", async () => {
    const fromPort = portResult({ successCount: 0 });
    const port = portReturning(fromPort);

    const result = await applyAnalysisSuggestions(port, snapshot, [refused]);

    expect(port.applySuggestions).toHaveBeenCalledExactlyOnceWith(
      [],
      snapshot,
      undefined,
      undefined
    );
    expect(result.failedSuggestions).toHaveLength(1);
  });
});
