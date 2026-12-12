import { describe, expect, it, vi } from "vitest";
import { CommentOnlySuggestionResolver } from "../CommentOnlySuggestionResolver";
import type { DocumentReviewStateInspector } from "../DocumentReviewStateInspector";
import type { ColocatedCommentContext } from "../ResolutionContext";
import { ResolveSuggestionResultFactory } from "../ResolveSuggestionResultFactory";
import type { SuggestionResolutionCleanup } from "../SuggestionResolutionCleanup";

/** Review state before the resolution runs. */
const pendingBefore = {
  pendingStylisticArtifacts: 1,
  hasPendingStylisticArtifacts: true,
  trackChangesActive: true,
};
/** Review state after the resolution runs. */
const pendingAfter = {
  pendingStylisticArtifacts: 0,
  hasPendingStylisticArtifacts: false,
  trackChangesActive: true,
};
/** Cleanup preview the resolver reports. */
const preview = { deletable: 0, kept: 3 };

/** Options that shape the fake environment of one test. */
type HarnessOptions = {
  ccSyncThrows?: boolean;
  colocatedComment?: ColocatedCommentContext | null;
};

/** Builds a comment-only resolver whose host-facing steps record their order. */
function makeHarness(options: HarnessOptions = {}) {
  const order: string[] = [];
  const context = {
    sync: vi.fn(async () => {
      order.push("sync");
      if (options.ccSyncThrows) {
        throw new Error("cc boom");
      }
    }),
  } as unknown as Word.RequestContext;
  const cc = {
    delete: vi.fn(() => order.push("cc-delete")),
  } as unknown as Word.ContentControl;
  const stateInspector = {
    inspect: vi.fn(async () => {
      order.push("inspect");
      return pendingAfter;
    }),
    deriveDocumentState: vi.fn(() => "idle"),
  } as unknown as DocumentReviewStateInspector;
  const cleanup = {
    previewCleanupExcludingComment: vi.fn(async () => {
      order.push("cleanup-preview");
      return preview;
    }),
    deleteLocatedStylisticComment: vi.fn(async () => {
      order.push("cleanup-comment");
      return true;
    }),
  } as unknown as SuggestionResolutionCleanup;
  const resultFactory = new ResolveSuggestionResultFactory("accept", stateInspector);
  const resolver = new CommentOnlySuggestionResolver(
    "s-co",
    resultFactory,
    stateInspector,
    cleanup
  );
  const colocatedComment =
    options.colocatedComment === undefined
      ? ({ comment: {}, range: {} } as unknown as ColocatedCommentContext)
      : options.colocatedComment;

  return { resolver, context, cc, cleanup, order, colocatedComment };
}

describe("CommentOnlySuggestionResolver", () => {
  it("deletes the anchor, inspects, previews, and deletes the comment as the last host operation", async () => {
    const { resolver, context, cc, cleanup, order, colocatedComment } = makeHarness();

    const result = await resolver.resolve({ context, cc, colocatedComment, pendingBefore });

    expect(order).toEqual(["cc-delete", "sync", "inspect", "cleanup-preview", "cleanup-comment"]);
    expect(cleanup.previewCleanupExcludingComment).toHaveBeenCalledWith(context, colocatedComment);
    expect(cleanup.deleteLocatedStylisticComment).toHaveBeenCalledWith(context, colocatedComment);
    expect(result.status).toBe("accepted");
    expect(result.commentDeleted).toBe(true);
    expect(result.pendingAfter).toBe(pendingAfter);
    expect(result.cleanupPreview).toBe(preview);
  });

  it("reports commentDeleted=false when no colocated comment exists", async () => {
    const harness = makeHarness({ colocatedComment: null });
    vi.mocked(harness.cleanup.deleteLocatedStylisticComment).mockResolvedValueOnce(false);

    const result = await harness.resolver.resolve({
      context: harness.context,
      cc: harness.cc,
      colocatedComment: null,
      pendingBefore,
    });

    expect(result.commentDeleted).toBe(false);
  });

  it("still deletes the comment and rethrows when the anchor deletion fails", async () => {
    const { resolver, context, cc, cleanup, order, colocatedComment } = makeHarness({
      ccSyncThrows: true,
    });

    await expect(
      resolver.resolve({ context, cc, colocatedComment, pendingBefore })
    ).rejects.toThrow("cc boom");

    expect(cleanup.previewCleanupExcludingComment).not.toHaveBeenCalled();
    expect(order[order.length - 1]).toBe("cleanup-comment");
  });
});
