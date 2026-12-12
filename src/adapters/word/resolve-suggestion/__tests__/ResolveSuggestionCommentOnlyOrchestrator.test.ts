import { describe, expect, it, vi } from "vitest";
import type { CommentOnlySuggestionResolver } from "../CommentOnlySuggestionResolver";
import { DocumentReviewStateInspector } from "../DocumentReviewStateInspector";
import { ResolutionObservabilityReporter } from "../ResolutionObservabilityAdapter";
import { ResolveSuggestionCommentOnlyOrchestrator } from "../ResolveSuggestionCommentOnlyOrchestrator";
import { ResolveSuggestionResultFactory } from "../ResolveSuggestionResultFactory";
import type { SuggestionLocator } from "../SuggestionLocator";
import { makeObservabilityPortSpy, makeReviewState } from "./ResolveSuggestionWorkflowTestHelper";

/** Builds the orchestrator over real factory/reporter and doubles for the Word-facing parts. */
function makeHarness(locateResult: {
  selectedCc: Word.ContentControl | null;
  locateStatus: string;
}) {
  const pendingBefore = makeReviewState(1);
  const pendingAfter = makeReviewState(0);
  const stateInspector = Object.assign(new DocumentReviewStateInspector(), {
    inspect: vi.fn(async () => pendingBefore),
  });
  const colocatedComment = { comment: {} as Word.Comment, range: {} as Word.Range };
  const locator = {
    locateCommentOnlyArtifacts: vi.fn(async () => ({ candidates: [], ...locateResult })),
    findColocatedStylisticComment: vi.fn(async () => colocatedComment),
  } as unknown as SuggestionLocator;
  const resolver = {
    resolve: vi.fn(async () => ({
      status: "accepted" as const,
      trackedChangesAffected: 0,
      commentDeleted: true,
      pendingAfter,
      documentState: "idle" as const,
    })),
  } as unknown as CommentOnlySuggestionResolver;
  const orchestrator = new ResolveSuggestionCommentOnlyOrchestrator(
    locator,
    resolver,
    new ResolveSuggestionResultFactory("accept", stateInspector),
    stateInspector,
    new ResolutionObservabilityReporter("s-co", "accept", makeObservabilityPortSpy())
  );
  return { orchestrator, locator, resolver, colocatedComment, pendingBefore, pendingAfter };
}

describe("ResolveSuggestionCommentOnlyOrchestrator", () => {
  it("fails closed as ambiguous-location without resolving anything", async () => {
    const harness = makeHarness({ selectedCc: null, locateStatus: "ambiguous-location" });

    const outcome = await harness.orchestrator.execute({} as Word.RequestContext);

    expect(outcome.status).toBe("ambiguous-location");
    expect(outcome.trackedChangesAffected).toBe(0);
    expect(outcome.error).toContain("ambigua");
    expect(outcome.pendingBefore).toBe(harness.pendingBefore);
    expect(harness.resolver.resolve).not.toHaveBeenCalled();
  });

  it("reports cc-not-found when the comment-only anchor is missing", async () => {
    const harness = makeHarness({ selectedCc: null, locateStatus: "cc-not-found" });

    const outcome = await harness.orchestrator.execute({} as Word.RequestContext);

    expect(outcome).toEqual({
      status: "cc-not-found",
      trackedChangesAffected: 0,
      commentDeleted: false,
      pendingBefore: harness.pendingBefore,
      pendingAfter: harness.pendingBefore,
    });
    expect(harness.locator.findColocatedStylisticComment).not.toHaveBeenCalled();
    expect(harness.resolver.resolve).not.toHaveBeenCalled();
  });

  it("resolves the located anchor with its colocated comment and maps the result", async () => {
    const selectedCc = {} as Word.ContentControl;
    const harness = makeHarness({ selectedCc, locateStatus: "confirmed-pending" });
    const context = {} as Word.RequestContext;

    const outcome = await harness.orchestrator.execute(context);

    expect(harness.resolver.resolve).toHaveBeenCalledWith({
      context,
      cc: selectedCc,
      colocatedComment: harness.colocatedComment,
      pendingBefore: harness.pendingBefore,
    });
    expect(outcome).toMatchObject({
      status: "accepted",
      commentDeleted: true,
      pendingBefore: harness.pendingBefore,
      pendingAfter: harness.pendingAfter,
    });
  });
});
