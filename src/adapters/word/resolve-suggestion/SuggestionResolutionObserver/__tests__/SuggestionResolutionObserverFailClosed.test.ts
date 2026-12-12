import { describe, expect, it, vi } from "vitest";
import {
  makeOperationalWrapperTag,
  makeOperationalWrapperTitle,
  makeResolveSuggestionContext,
} from "../../../__tests__/WordAdapterActionTestHelper";
import { SuggestionLocator } from "../../SuggestionLocator";
import { makeWorkflowSuggestion } from "../../__tests__/ResolveSuggestionWorkflowTestHelper";
import { SuggestionResolutionObserver } from "../SuggestionResolutionObserver";

/** Builds a wrapper title that matches the observer fixture suggestion. */
function makeMatchingTitle(extra: Record<string, unknown> = {}) {
  return makeOperationalWrapperTitle({
    suggestionId: "s-workflow",
    insertedTag: "stylistic:track-change:s-workflow",
    deletedValue: "original",
    anchorValue: "El texto original.",
    ...extra,
  });
}

/** Observes the selected wrapper of the fake context with the fixture suggestion. */
async function observe(context: ReturnType<typeof makeResolveSuggestionContext>) {
  const suggestion = makeWorkflowSuggestion();
  const observer = new SuggestionResolutionObserver(suggestion, new SuggestionLocator(suggestion));
  return {
    observer,
    candidates: context._ccItems as unknown as Word.ContentControl[],
    selectedCc: context._cc as unknown as Word.ContentControl,
    requestContext: context as unknown as Word.RequestContext,
  };
}

describe("SuggestionResolutionObserver fail-closed observations", () => {
  it("reports identity-lost when the wrapper title does not identify this suggestion", async () => {
    const context = makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: "not-an-operational-wrapper-title",
      comments: [],
    });
    const { observer, requestContext, candidates, selectedCc } = await observe(context);

    const result = await observer.observeResolutionCandidates(
      requestContext,
      candidates,
      selectedCc
    );

    expect(result.observationStatus).toBe("identity-lost");
    expect(result.trackedChanges).toEqual([]);
    expect(result.group).toBeUndefined();
    expect(result.debugMetadata).toMatchObject({
      selectedCcTitleKind: "invalid-or-missing",
      observationStatus: "identity-lost",
      ccRangeTrackedChangesCount: 0,
    });
  });

  it("reports ambiguous-location when the declared group is incomplete", async () => {
    const context = makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: makeMatchingTitle({ groupId: "group-a", groupIndex: 0, groupSize: 2 }),
      comments: [],
    });
    const { observer, requestContext, candidates, selectedCc } = await observe(context);

    const result = await observer.observeResolutionCandidates(
      requestContext,
      candidates,
      selectedCc
    );

    expect(result.observationStatus).toBe("ambiguous-location");
    expect(result.group?.status).toBe("ambiguous");
    expect(result.debugMetadata).toMatchObject({
      wrapperGroupId: "group-a",
      wrapperGroupStatus: "ambiguous",
    });
  });

  it("reports unobservable when the wrapper owns no tracked change", async () => {
    const context = makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: makeMatchingTitle(),
      rangeTCItems: [],
      comments: [],
    });
    const { observer, requestContext, candidates, selectedCc } = await observe(context);

    const result = await observer.observeResolutionCandidates(
      requestContext,
      candidates,
      selectedCc
    );

    expect(result.observationStatus).toBe("unobservable");
    expect(result.trackedChanges).toEqual([]);
  });
});

describe("SuggestionResolutionObserver.observeResolutionCandidatesForSemanticSide", () => {
  /** Builds a context whose wrapper owns one Added and one Deleted tracked change. */
  function makeReplaceContext() {
    return makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: makeMatchingTitle(),
      rangeTCItems: [
        { id: "tc-added", type: "Added", accept: vi.fn(), reject: vi.fn() },
        { id: "tc-deleted", type: "Deleted", accept: vi.fn(), reject: vi.fn() },
      ],
      comments: [],
    });
  }

  it("keeps only the tracked changes of the requested side", async () => {
    const { observer, requestContext, candidates, selectedCc } =
      await observe(makeReplaceContext());

    const result = await observer.observeResolutionCandidatesForSemanticSide(
      requestContext,
      candidates,
      selectedCc,
      "Added"
    );

    expect(result.observationStatus).toBe("confirmed-pending");
    expect(result.trackedChanges.map((change) => change.type)).toEqual(["Added"]);
    expect(result.debugMetadata?.observationStatus).toBe("confirmed-pending");
  });

  it("degrades to unobservable when the requested side has no tracked change", async () => {
    const onlyAdded = makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: makeMatchingTitle(),
      rangeTCItems: [{ id: "tc-added", type: "Added", accept: vi.fn(), reject: vi.fn() }],
      comments: [],
    });
    const { observer, requestContext, candidates, selectedCc } = await observe(onlyAdded);

    const result = await observer.observeResolutionCandidatesForSemanticSide(
      requestContext,
      candidates,
      selectedCc,
      "Deleted"
    );

    expect(result.observationStatus).toBe("unobservable");
    expect(result.trackedChanges).toEqual([]);
    expect(result.debugMetadata?.observationStatus).toBe("unobservable");
  });

  it("returns a fail-closed observation untouched", async () => {
    const context = makeResolveSuggestionContext({
      ccFound: true,
      ccTag: makeOperationalWrapperTag("s-workflow"),
      ccTitle: "garbage",
      comments: [],
    });
    const { observer, requestContext, candidates, selectedCc } = await observe(context);

    const result = await observer.observeResolutionCandidatesForSemanticSide(
      requestContext,
      candidates,
      selectedCc,
      "Added"
    );

    expect(result.observationStatus).toBe("identity-lost");
  });
});
