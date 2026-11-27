import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import {
  createRange,
  installWordContext,
  makeSuggestion,
} from "./ApplySuggestionCommandTestHelper";
import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";

const textLocator = new WordTextLocatorAdapter();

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
      locateFailure: { stage: "context" },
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
      locateFailure: { stage: "context" },
    });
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
    });
    expect(env.anchorRange.insertText).not.toHaveBeenCalled();
  });
});
