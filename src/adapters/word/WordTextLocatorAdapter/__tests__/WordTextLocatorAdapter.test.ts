import { describe, expect, it, vi } from "vitest";
import type { WordSearchContainer } from "../../WordTextLocatorContext";
import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";

/** Fake range identified by an id so assertions can tell results apart. */
type MockRange = { id: string };

/** Fake search container that records the searches it receives. */
type MockSearchContainer = WordSearchContainer & {
  search: ReturnType<typeof vi.fn>;
  load: ReturnType<typeof vi.fn>;
};

/** Creates a minimal fake RangeCollection for locator tests. */
function createRangeCollection(items: MockRange[]) {
  return {
    items,
    load: vi.fn(),
  } as unknown as Word.RangeCollection;
}

/** Creates a minimal Word-like search container whose search returns `items`. */
function createSearchContainer(items: MockRange[]): MockSearchContainer {
  return {
    load: vi.fn(),
    search: vi.fn(() => createRangeCollection(items)),
  };
}

/** Creates a request context whose sync fails with `message`. */
function createFailingRequestContext(message: string) {
  return {
    sync: vi.fn(async () => {
      throw new Error(message);
    }),
  } as unknown as Word.RequestContext;
}

/** Creates a minimal request context mock for locator tests. */
function createRequestContext() {
  return {
    sync: vi.fn(async () => undefined),
  } as unknown as Word.RequestContext;
}

describe("WordTextLocatorAdapter", () => {
  it("returns the first exact-match result when Word finds it directly", async () => {
    const exactRange: MockRange = { id: "exact" };
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer([exactRange]);

    const result = await adapter.locate({
      context: createRequestContext(),
      container,
      searchText: "texto original",
    });

    expect(result).toBe(exactRange);
    expect(container.search).toHaveBeenCalledTimes(1);
    expect(container.search).toHaveBeenCalledWith("texto original", {
      matchCase: true,
      matchWholeWord: false,
    });
  });

  it("finds nothing when Word's exact search finds nothing, without reading the container text", async () => {
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer([]);

    const result = await adapter.locate({
      context: createRequestContext(),
      container,
      searchText: "texto original",
    });

    expect(result).toBeNull();
    expect(container.load).not.toHaveBeenCalled();
    expect(container.search.mock.calls).toEqual([
      ["texto original", { matchCase: true, matchWholeWord: false }],
    ]);
  });

  it("finds nothing when Word rejects the text as invalid or too long", async () => {
    const longSearchText = `Prefijo ${"x".repeat(270)}`;
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer([{ id: "never-loaded" }]);

    const result = await adapter.locate({
      context: createFailingRequestContext("SearchStringInvalidOrTooLong"),
      container,
      searchText: longSearchText,
    });

    expect(result).toBeNull();
    expect(container.load).not.toHaveBeenCalled();
    expect(container.search.mock.calls).toEqual([
      [longSearchText, { matchCase: true, matchWholeWord: false }],
    ]);
  });

  it("rethrows a Word failure that is not a rejected search text", async () => {
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer([{ id: "never-loaded" }]);

    await expect(
      adapter.locate({
        context: createFailingRequestContext("GeneralException"),
        container,
        searchText: "texto original",
      })
    ).rejects.toThrow("GeneralException");
  });
});
