import { describe, expect, it, vi } from "vitest";
import type { WordSearchContainer } from "../WordTextLocatorContext.types";
import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";

type MockRange = { id: string };

type SearchOutcome = { kind: "results"; items: MockRange[] } | { kind: "invalid" };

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

/** Creates a minimal Word-like search container with sequenced outcomes. */
function createSearchContainer(outcomes: SearchOutcome[]): MockSearchContainer {
  return {
    load: vi.fn(),
    search: vi.fn((_searchText: string, _options: Record<string, boolean>) => {
      const next = outcomes.shift();
      if (!next) {
        return createRangeCollection([]);
      }

      if (next.kind === "invalid") {
        throw new Error("SearchStringInvalidOrTooLong");
      }

      return createRangeCollection(next.items);
    }),
  };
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
    const container = createSearchContainer([{ kind: "results", items: [exactRange] }]);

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
    const container = createSearchContainer([
      { kind: "results", items: [] },
      { kind: "results", items: [{ id: "never-asked" }] },
    ]);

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
    const container = createSearchContainer([
      { kind: "invalid" },
      { kind: "results", items: [{ id: "never-asked" }] },
    ]);

    const result = await adapter.locate({
      context: createRequestContext(),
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
    const container = createSearchContainer([]);
    const context = {
      sync: vi.fn(async () => {
        throw new Error("GeneralException");
      }),
    } as unknown as Word.RequestContext;

    await expect(
      adapter.locate({ context, container, searchText: "texto original" })
    ).rejects.toThrow("GeneralException");
  });
});
