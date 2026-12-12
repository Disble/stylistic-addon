import type {
  DocumentReviewState,
  DocumentReviewUiState,
} from "../../../../domain/review/DocumentReviewStateMachine";
import { describe, expect, it, vi } from "vitest";
import { ResolveSuggestionResultFactory } from "../ResolveSuggestionResultFactory";

describe("ResolveSuggestionResultFactory", () => {
  it("builds an identity-lost result with the expected retry-safe error message", async () => {
    const pendingBefore = {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    };
    const pendingAfter = {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    };
    const factory = new ResolveSuggestionResultFactory("accept", {
      deriveDocumentState: vi.fn(
        (_reviewState: DocumentReviewState): DocumentReviewUiState => "pending-review"
      ),
      inspect: vi.fn().mockResolvedValue(pendingAfter),
    });

    const result = await factory.buildObservationFailureResult(
      {} as Word.RequestContext,
      "identity-lost",
      pendingBefore
    );

    expect(result.status).toBe("identity-lost");
    expect(result.error).toContain("operational-wrapper");
    expect(result.pendingAfter).toBe(pendingAfter);
  });

  it("builds a stable outer-catch error result from the provided fallback state", () => {
    const pendingAfter = {
      pendingStylisticArtifacts: 0,
      hasPendingStylisticArtifacts: false,
      trackChangesActive: false,
    };
    const deriveDocumentState = vi.fn(
      (_reviewState: DocumentReviewState): DocumentReviewUiState => "idle"
    );
    const factory = new ResolveSuggestionResultFactory("reject", {
      deriveDocumentState,
      inspect: vi.fn(),
    });

    const result = factory.buildErrorResult("boom", pendingAfter, "execute");

    expect(result).toEqual({
      status: "error",
      trackedChangesAffected: 0,
      commentDeleted: false,
      pendingAfter,
      documentState: "idle",
      error: "boom",
      errorPhase: "execute",
    });
    expect(deriveDocumentState).toHaveBeenCalledWith(pendingAfter);
  });

  it("carries the cleanup preview into the resolution result only when provided", () => {
    const pending = {
      pendingStylisticArtifacts: 0,
      hasPendingStylisticArtifacts: false,
      trackChangesActive: true,
    };
    const factory = new ResolveSuggestionResultFactory("accept", {
      deriveDocumentState: vi.fn((): DocumentReviewUiState => "idle"),
      inspect: vi.fn(),
    });

    const withPreview = factory.buildResolutionResult(
      "accepted",
      1,
      true,
      pending,
      pending,
      undefined,
      undefined,
      { deletable: 0, kept: 2 }
    );
    const withoutPreview = factory.buildResolutionResult("accepted", 1, true, pending, pending);

    expect(withPreview.cleanupPreview).toEqual({ deletable: 0, kept: 2 });
    expect("cleanupPreview" in withoutPreview).toBe(false);
  });
});

describe("ResolveSuggestionResultFactory failure copy and statuses", () => {
  /** Builds a factory over a fixed pending state for the copy tests. */
  function makeFactory(action: "accept" | "reject") {
    const pendingAfter = {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    };
    return {
      pendingAfter,
      factory: new ResolveSuggestionResultFactory(action, {
        deriveDocumentState: vi.fn((): DocumentReviewUiState => "pending-review"),
        inspect: vi.fn().mockResolvedValue(pendingAfter),
      }),
    };
  }

  it("maps the action to its terminal success status", () => {
    expect(makeFactory("accept").factory.toResolutionStatus()).toBe("accepted");
    expect(makeFactory("reject").factory.toResolutionStatus()).toBe("rejected");
  });

  it.each([
    ["ambiguous-location", "ambigua"],
    ["mixed-group", "grupo contiguo"],
    ["unobservable", "no expuso suficiente evidencia"],
  ] as const)("explains a %s observation failure to the user", async (status, fragment) => {
    const { factory, pendingAfter } = makeFactory("accept");

    const result = await factory.buildObservationFailureResult(
      {} as Word.RequestContext,
      status,
      pendingAfter
    );

    expect(result.status).toBe(status);
    expect(result.trackedChangesAffected).toBe(0);
    expect(result.error).toContain(fragment);
  });

  it("carries the error and execution report into the resolution result", () => {
    const { factory, pendingAfter } = makeFactory("accept");
    const executionReport = { attempted: 2, completed: 1, remaining: 1 };

    const result = factory.buildResolutionResult(
      "unobservable",
      1,
      false,
      pendingAfter,
      pendingAfter,
      "algo falló",
      executionReport
    );

    expect(result.error).toBe("algo falló");
    expect(result.executionReport).toBe(executionReport);
  });

  it("counts the completed changes of the execution report in an error result", () => {
    const { factory, pendingAfter } = makeFactory("reject");
    const executionReport = { attempted: 3, completed: 2, remaining: 1, error: "boom" };

    const result = factory.buildErrorResult(
      "boom",
      pendingAfter,
      "cleanup-metadata",
      executionReport
    );

    expect(result.trackedChangesAffected).toBe(2);
    expect(result.errorPhase).toBe("cleanup-metadata");
    expect(result.executionReport).toBe(executionReport);
  });
});
