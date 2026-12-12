import { afterEach, describe, expect, it, vi } from "vitest";

import { WordPendingSuggestionArtifactsAdapter } from "../WordPendingSuggestionArtifactsAdapter";
import { installWordWithContext } from "../../../__tests__/WordAdapterTestHelper";

/** Installs a fake Word global whose content controls carry the given tags. */
function installTags(tags: Array<string | null>) {
  const collection: { load: ReturnType<typeof vi.fn>; items?: Array<{ tag: string | null }> } = {
    load: vi.fn(),
  };
  Object.defineProperty(collection, "items", {
    get: () => {
      throw new Error("items read before sync");
    },
    configurable: true,
  });
  const context = {
    document: { contentControls: collection },
    sync: vi.fn(async () => {
      Object.defineProperty(collection, "items", { value: tags.map((tag) => ({ tag })) });
    }),
  };
  installWordWithContext(context);
  return collection;
}

describe("WordPendingSuggestionArtifactsAdapter", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("returns the ids of operational wrappers and comment-only content controls", async () => {
    const collection = installTags([
      "stylistic-operational-wrapper:aaaa000000000001",
      "stylistic:track-change:aaaa000000000001",
      "stylistic:comment-only:bbbb000000000002",
      "stylistic:track-change:cccc000000000003",
      null,
      "someone-else:dddd",
    ]);

    const ids = await new WordPendingSuggestionArtifactsAdapter().getPendingSuggestionIds();

    expect(collection.load).toHaveBeenCalledWith("items/tag");
    expect([...ids].sort()).toEqual(["aaaa000000000001", "bbbb000000000002"]);
  });

  it("returns an empty set for a document without Stylistic content controls", async () => {
    installTags([]);

    await expect(
      new WordPendingSuggestionArtifactsAdapter().getPendingSuggestionIds()
    ).resolves.toEqual(new Set());
  });
});
