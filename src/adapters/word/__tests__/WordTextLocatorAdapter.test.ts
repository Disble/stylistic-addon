import { describe, expect, it, vi } from "vitest";
import type { WordSearchContainer } from "../WordTextLocatorContext.types";
import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";

type MockRange = { id: string };

type SearchOutcome = { kind: "results"; items: MockRange[] } | { kind: "invalid" };

type MockSearchContainer = WordSearchContainer & {
  search: ReturnType<typeof vi.fn>;
};

/** Creates a minimal fake RangeCollection for locator tests. */
function createRangeCollection(items: MockRange[]) {
  return {
    items,
    load: vi.fn(),
  } as unknown as Word.RangeCollection;
}

/** Creates a minimal Word-like search container with sequenced outcomes. */
function createSearchContainer(text: string, outcomes: SearchOutcome[]): MockSearchContainer {
  return {
    text,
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
    const container = createSearchContainer("Contexto con texto original.", [
      { kind: "results", items: [exactRange] },
    ]);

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

  it("asks Word only for exact text: a miss goes straight to the scan of the container text", async () => {
    const scannedRange: MockRange = { id: "scanned" };
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer("Contexto con texto\n\noriginal.", [
      { kind: "results", items: [] },
      { kind: "results", items: [scannedRange] },
    ]);

    const result = await adapter.locate({
      context: createRequestContext(),
      container,
      searchText: "texto original",
    });

    expect(result).toBe(scannedRange);
    expect(container.load).toHaveBeenCalledWith("text");
    expect(container.search.mock.calls).toEqual([
      ["texto original", { matchCase: true, matchWholeWord: false }],
      ["texto\n\noriginal", { matchCase: true, matchWholeWord: false }],
    ]);
  });

  it("scans without asking Word first when the text exceeds Word's 256-char limit", async () => {
    const longSearchText = `Prefijo ${"x".repeat(270)}`;
    const scannedRange: MockRange = { id: "scanned" };
    const adapter = new WordTextLocatorAdapter();
    const container = createSearchContainer(longSearchText, [
      { kind: "results", items: [scannedRange] },
    ]);

    const result = await adapter.locate({
      context: createRequestContext(),
      container,
      searchText: longSearchText,
    });

    expect(result).toBe(scannedRange);
    expect(container.search).toHaveBeenCalledTimes(1);
    const [locator, options] = container.search.mock.calls[0] ?? [];
    expect(longSearchText.startsWith(locator)).toBe(true);
    expect(locator.length).toBeLessThanOrEqual(256);
    expect(options).toEqual({ matchCase: true, matchWholeWord: false });
  });

  it("finds nothing when Word rejects the locator the scan derived", async () => {
    const adapter = new WordTextLocatorAdapter();
    const searchText = "—¿Sabes quién es la tercera? " + "A".repeat(260);
    const container = createSearchContainer(`${searchText} final`, [
      { kind: "invalid" },
      { kind: "results", items: [{ id: "never-asked" }] },
    ]);

    const result = await adapter.locate({
      context: createRequestContext(),
      container,
      searchText,
    });

    expect(result).toBeNull();
    expect(container.search).toHaveBeenCalledTimes(1);
  });
});
