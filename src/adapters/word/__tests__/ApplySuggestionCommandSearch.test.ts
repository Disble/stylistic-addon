import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import {
  createRange,
  createSearchMock,
  installWordContext,
  makeSuggestion,
} from "./ApplySuggestionCommandTestHelper";
import type { MockRange } from "./ApplySuggestionCommandTestHelper.types";
import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";

const textLocator = new WordTextLocatorAdapter();

type MockParagraphRange = { text: string; load: ReturnType<typeof vi.fn> };

/** Returns the mocked whole-paragraph range that holds a mocked range. */
function paragraphOf(range: MockRange): MockParagraphRange {
  const getFirst = range.paragraphs.getFirst as unknown as () => {
    getRange: (rangeLocation: string) => MockParagraphRange;
  };
  return getFirst().getRange("Whole");
}

describe("ApplySuggestionCommand search behavior", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("returns a distinct error when the surrounding context cannot be located", async () => {
    installWordContext({ contextSearchSequence: [[], [], []] });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: { stage: "context", observedTextUnavailable: "anchor-not-found" },
    });
  });

  it("reports the paragraph that holds the anchor when the context is stale", async () => {
    const env = installWordContext({ documentText: "Otro texto." });
    const paragraphText = "El reloj y los audífonos fuefueron un regalo con texto original.";
    const anchorInBody = createRange({ text: "texto original", paragraphText });
    env.context.document.body.search = vi.fn((searchText: string) => ({
      items: searchText === "texto original" ? [anchorInBody] : [],
      load: vi.fn(),
    }));

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: { stage: "context", observedText: paragraphText },
    });
    expect(anchorInBody.insertText).not.toHaveBeenCalled();
  });

  it("keeps a clean context miss when the diagnostic read itself fails", async () => {
    const env = installWordContext({ documentText: "Otro texto." });
    env.context.document.body.search = vi.fn((searchText: string) => {
      if (searchText === "texto original") {
        throw new Error("GeneralException");
      }
      return { items: [], load: vi.fn() };
    });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: { stage: "context", observedTextUnavailable: "read-failed" },
    });
  });

  it("locates through the rebased context when an earlier change made the original stale", async () => {
    const env = installWordContext({ documentText: "Otro texto." });
    const rebasedContext = "Contexto fueronfue con texto original.";
    const search = vi.fn((searchText: string) => ({
      items: searchText === rebasedContext ? [env.bodyRange] : [],
      load: vi.fn(),
    }));
    env.context.document.body.search = search;

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator, {
      rebasedContext,
    }).execute();

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(search.mock.calls[0]?.[0]).toBe("Contexto con texto original.");
    expect(env.anchorRange.insertText).toHaveBeenCalledWith("texto sugerido", "Replace");
  });

  it("never searches the rebased context while the original context still matches", async () => {
    const env = installWordContext();

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator, {
      rebasedContext: "Contexto fueronfue con texto original.",
    }).execute();

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(env.context.document.body.search).toHaveBeenCalledTimes(1);
    expect(env.context.document.body.search).toHaveBeenCalledWith("Contexto con texto original.", {
      matchCase: true,
      matchWholeWord: false,
    });
  });

  it("stays not found when neither the original nor the rebased context is in the document", async () => {
    const env = installWordContext({ documentText: "Otro texto." });
    env.context.document.body.search = vi.fn(() => ({ items: [], load: vi.fn() }));

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator, {
      rebasedContext: "Contexto fueronfue con texto original.",
    }).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: {
        stage: "context",
        rebasedContext: "Contexto fueronfue con texto original.",
        observedTextUnavailable: "anchor-not-found",
      },
    });
    expect(env.anchorRange.insertText).not.toHaveBeenCalled();
  });

  it("reports the paragraph Word exposes after the change when it differs from the one before", async () => {
    const env = installWordContext();
    const paragraph = paragraphOf(env.anchorRange);
    const insertText = env.anchorRange.insertText as unknown as (
      text: string,
      insertLocation: string
    ) => unknown;
    env.anchorRange.insertText = vi.fn((text: string, insertLocation: string) => {
      paragraph.text = "Contexto con texto sugeridotexto original.";
      return insertText(text, insertLocation);
    });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toMatchObject({
      success: true,
      mutationPatch: {
        originalText: "Contexto con texto original.",
        observedText: "Contexto con texto sugeridotexto original.",
      },
    });
  });

  it("keeps the apply successful when the paragraph cannot be read after the change", async () => {
    const env = installWordContext();
    const paragraph = paragraphOf(env.anchorRange);
    paragraph.load = vi
      .fn()
      .mockImplementationOnce(() => undefined)
      .mockImplementation(() => {
        throw new Error("GeneralException");
      });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(result.mutationPatch).not.toHaveProperty("observedText");
    expect(paragraph.load).toHaveBeenCalledTimes(2);
  });

  it("returns a distinct error when the anchor is missing inside the located context", async () => {
    installWordContext({
      contextSearchSequence: [[createRange({ text: "Contexto con texto original." })]],
      anchorSearchSequence: [[], [], []],
    });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: { stage: "anchor", observedText: "Contexto con texto original." },
    });
  });

  it("searches the anchor only inside the located context, never in its paragraph", async () => {
    const anchorInParagraph = createRange({ text: "texto original" });
    const partialContext = createRange({
      text: "Contex",
      paragraphText: "Contexto con texto original.",
      searchSequence: [[]],
    });
    const paragraphSearch = createSearchMock([[anchorInParagraph]]);
    Object.assign(paragraphOf(partialContext), { search: paragraphSearch });
    installWordContext({ contextSearchSequence: [[partialContext]] });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor no encontrado en el contexto",
      locateFailure: { stage: "anchor", observedText: "Contexto con texto original." },
    });
    expect(partialContext.search).toHaveBeenCalledTimes(1);
    expect(paragraphSearch).not.toHaveBeenCalled();
    expect(anchorInParagraph.insertText).not.toHaveBeenCalled();
  });

  it("uses body search for context and context search for anchor before replacing text", async () => {
    const env = installWordContext();

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(env.context.document.body.search).toHaveBeenCalledWith("Contexto con texto original.", {
      matchCase: true,
      matchWholeWord: false,
    });
    expect(env.bodyRange.search).toHaveBeenCalledWith("texto original", {
      matchCase: true,
      matchWholeWord: false,
    });
    expect(env.anchorRange.insertText).toHaveBeenCalledWith("texto sugerido", "Replace");
  });

  it("changes nothing when the wrapper Word created does not hold the whole anchor", async () => {
    const env = installWordContext();
    env.operationalWrapperRange.search = createSearchMock([[]]);

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "No se pudo re-localizar el anchor dentro del wrapper operacional",
    });
    expect(env.operationalWrapperRange.search).toHaveBeenCalledWith("texto original", {
      matchCase: true,
      matchWholeWord: false,
    });
    expect(env.anchorRange.insertText).not.toHaveBeenCalled();
  });

  it("aborts before mutation when the anchor is already covered by a content control", async () => {
    const env = installWordContext({
      anchorRangeParentCC: {
        tag: "stylistic:track-change:existing",
        isNullObject: false,
      },
    });

    const result = await new ApplySuggestionCommand(makeSuggestion(), textLocator).execute();

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: "Anchor cubierto por un Content Control existente",
      coveredByExistingContentControl: true,
    });
    expect(env.anchorRange.insertText).not.toHaveBeenCalled();
  });
});
