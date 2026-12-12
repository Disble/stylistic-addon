import { afterEach, describe, expect, it, vi } from "vitest";
import type { SuggestionObservationStatus } from "../../../domain/suggestion/Suggestion.types";
import type { SuggestionArtifactLocator } from "../location/SuggestionArtifactLocator";
import type { SuggestionTextRangeLocator } from "../location/SuggestionTextRangeLocator";
import { WordSuggestionNavigationAdapter } from "../WordSuggestionNavigationAdapter";
import { installWordWithContext, makeSuggestion } from "./WordAdapterActionTestHelper";

/** Located-artifact result shape the fake locator returns. */
type LocatedArtifact = {
  candidates: unknown[];
  selectedCc: unknown;
  locateStatus: SuggestionObservationStatus | "cc-not-found";
};

/** Builds a navigation adapter whose collaborators are the provided fakes. */
function makeAdapter(artifact: LocatedArtifact, fallbackRange: unknown = null) {
  const locateOperationalWrapper = vi.fn().mockResolvedValue(artifact);
  const locateCommentOnlyArtifact = vi.fn().mockResolvedValue(artifact);
  const locateAnchorInContext = vi.fn().mockResolvedValue(fallbackRange);
  const adapter = new WordSuggestionNavigationAdapter(
    { locate: vi.fn() },
    { locateOperationalWrapper, locateCommentOnlyArtifact } as unknown as SuggestionArtifactLocator,
    { locateAnchorInContext } as unknown as SuggestionTextRangeLocator
  );
  return { adapter, locateOperationalWrapper, locateCommentOnlyArtifact, locateAnchorInContext };
}

/** Installs a Word.run mock and returns its context. */
function installContext() {
  const context = {
    document: { body: {} },
    sync: vi.fn().mockResolvedValue(undefined),
  };
  installWordWithContext(context);
  return context;
}

describe("WordSuggestionNavigationAdapter artifact outcomes", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it.each([
    ["identity-lost", "identity-lost"],
    ["mixed-group", "mixed-group"],
    ["ambiguous-location", "multiple-artifacts"],
  ] as const)(
    "reports %s artifacts as ambiguous without falling back to text",
    async (status, reason) => {
      installContext();
      const { adapter, locateAnchorInContext } = makeAdapter({
        candidates: [],
        selectedCc: null,
        locateStatus: status,
      });

      await expect(adapter.navigateToText(makeSuggestion())).resolves.toEqual({
        status: "ambiguous",
        reason,
      });
      expect(locateAnchorInContext).not.toHaveBeenCalled();
    }
  );

  it("selects the canonical content control of a comment-only suggestion", async () => {
    const select = vi.fn();
    installContext();
    const { adapter, locateCommentOnlyArtifact, locateOperationalWrapper } = makeAdapter({
      candidates: [],
      selectedCc: { getRange: () => ({ select }) },
      locateStatus: "confirmed-pending",
    });

    await expect(adapter.navigateToText(makeSuggestion({ type: "comment-only" }))).resolves.toEqual(
      { status: "navigated" }
    );
    expect(locateCommentOnlyArtifact).toHaveBeenCalledOnce();
    expect(locateOperationalWrapper).not.toHaveBeenCalled();
    expect(select).toHaveBeenCalledOnce();
  });

  it("selects the contextual fallback range when no artifact exists", async () => {
    const select = vi.fn();
    const context = installContext();
    const { adapter } = makeAdapter(
      { candidates: [], selectedCc: null, locateStatus: "cc-not-found" },
      { select }
    );

    await expect(adapter.navigateToText(makeSuggestion())).resolves.toEqual({
      status: "navigated",
    });
    expect(select).toHaveBeenCalledOnce();
    expect(context.sync).toHaveBeenCalled();
  });

  it("does nothing when asked to select a missing range", async () => {
    const context = installContext();
    const { adapter } = makeAdapter({
      candidates: [],
      selectedCc: null,
      locateStatus: "cc-not-found",
    });

    await adapter.selectRange(context as never, null);

    expect(context.sync).not.toHaveBeenCalled();
  });

  it("returns a word-error result when the host run fails", async () => {
    (globalThis as unknown as { Word: unknown }).Word = {
      run: vi.fn().mockRejectedValue(new Error("boom")),
    };
    const { adapter } = makeAdapter({
      candidates: [],
      selectedCc: null,
      locateStatus: "cc-not-found",
    });

    await expect(adapter.navigateToText(makeSuggestion())).resolves.toEqual({
      status: "failed",
      reason: "word-error",
    });
  });
});
