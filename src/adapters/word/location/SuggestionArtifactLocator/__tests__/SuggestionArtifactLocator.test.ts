import { describe, expect, it, vi } from "vitest";
import {
  makeOperationalWrapperTag,
  makeOperationalWrapperTitle,
  makeSuggestion,
} from "../../../__tests__/WordAdapterActionTestHelper";
import { SuggestionArtifactLocator } from "../SuggestionArtifactLocator";

/** Fake content control carrying only the metadata the locator reads. */
type FakeControl = { tag: string; title?: string | null };

/** Builds a request context whose exact-tag lookup returns the given controls. */
function makeContext(items: FakeControl[]) {
  const getByTag = vi.fn(() => ({ items, load: vi.fn() }));
  const context = {
    document: { contentControls: { getByTag } },
    sync: vi.fn().mockResolvedValue(undefined),
  } as unknown as Word.RequestContext;
  return { context, getByTag };
}

describe("SuggestionArtifactLocator.locateOperationalWrapper", () => {
  const locator = new SuggestionArtifactLocator();
  const suggestion = makeSuggestion();
  const tag = makeOperationalWrapperTag(suggestion.id);
  const validTitle = makeOperationalWrapperTitle({
    suggestionId: suggestion.id,
    deletedValue: suggestion.anchor,
    anchorValue: suggestion.context,
  });

  it("selects the only wrapper whose identity validates", async () => {
    const control = { tag, title: validTitle };
    const { context, getByTag } = makeContext([control]);

    const result = await locator.locateOperationalWrapper(context, suggestion);

    expect(getByTag).toHaveBeenCalledWith(tag);
    expect(result.locateStatus).toBe("confirmed-pending");
    expect(result.selectedCc).toBe(control);
  });

  it("reports cc-not-found when no control carries the tag", async () => {
    const { context } = makeContext([]);

    await expect(locator.locateOperationalWrapper(context, suggestion)).resolves.toMatchObject({
      locateStatus: "cc-not-found",
      selectedCc: null,
    });
  });

  it("reports ambiguous-location when several wrappers validate", async () => {
    const { context } = makeContext([
      { tag, title: validTitle },
      { tag, title: validTitle },
    ]);

    await expect(locator.locateOperationalWrapper(context, suggestion)).resolves.toMatchObject({
      locateStatus: "ambiguous-location",
      selectedCc: null,
    });
  });

  it("reports identity-lost when a wrapper carries malformed Stylistic metadata", async () => {
    const { context } = makeContext([{ tag, title: 'stylistic-meta-v2:{"broken":' }]);

    await expect(locator.locateOperationalWrapper(context, suggestion)).resolves.toMatchObject({
      locateStatus: "identity-lost",
      selectedCc: null,
    });
  });

  it("reports ambiguous-location for a wrapper whose title is not Stylistic metadata or is missing", async () => {
    const { context } = makeContext([
      { tag, title: "texto" },
      { tag, title: null },
    ]);

    await expect(locator.locateOperationalWrapper(context, suggestion)).resolves.toMatchObject({
      locateStatus: "ambiguous-location",
      selectedCc: null,
    });
  });
});

describe("SuggestionArtifactLocator.locateCommentOnlyArtifact", () => {
  const locator = new SuggestionArtifactLocator();
  const suggestion = makeSuggestion({ type: "comment-only" });

  it("trusts exact tag uniqueness for comment-only suggestions", async () => {
    const control = { tag: "stylistic:comment-only:s-1" };
    const single = makeContext([control]);
    const duplicated = makeContext([control, control]);

    await expect(
      locator.locateCommentOnlyArtifact(single.context, suggestion)
    ).resolves.toMatchObject({
      locateStatus: "confirmed-pending",
      selectedCc: control,
    });
    expect(single.getByTag).toHaveBeenCalledWith("stylistic:comment-only:s-1");
    await expect(
      locator.locateCommentOnlyArtifact(duplicated.context, suggestion)
    ).resolves.toMatchObject({ locateStatus: "ambiguous-location", selectedCc: null });
  });
});
