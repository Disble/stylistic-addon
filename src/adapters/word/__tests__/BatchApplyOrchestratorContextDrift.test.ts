import { beforeEach, describe, expect, it, vi } from "vitest";
import type { CommandResult } from "../../../domain/DocumentApplication.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { BatchApplyOrchestrator } from "../BatchApplyOrchestrator";

const hoistedCommandMocks = vi.hoisted(() => ({
  constructed: vi.fn<(suggestionId: string, rebasedContext: string | undefined) => void>(),
  execute: vi.fn<(suggestion: Suggestion) => Promise<CommandResult>>(),
}));

vi.mock("../ApplySuggestionCommand", () => ({
  ApplySuggestionCommand: class {
    private readonly suggestion: Suggestion;

    constructor(
      suggestion: Suggestion,
      _textLocator: unknown,
      options?: { rebasedContext?: string }
    ) {
      this.suggestion = suggestion;
      hoistedCommandMocks.constructed(suggestion.id, options?.rebasedContext);
    }

    execute() {
      return hoistedCommandMocks.execute(this.suggestion);
    }
  },
}));

const SENTENCE = "El reloj y audífonos fue un regalo de su madre.";
const SENTENCE_AFTER_VERB = "El reloj y audífonos fueronfue un regalo de su madre.";

describe("BatchApplyOrchestrator context drift inside one sentence", () => {
  beforeEach(() => {
    vi.clearAllMocks();
    hoistedCommandMocks.execute.mockResolvedValue({ success: true, commandId: "ok" });
  });

  it("gives a pending suggestion the context Word exposes after an earlier change in its sentence", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    applyReturnsParagraph("s-verb", SENTENCE, SENTENCE_AFTER_VERB);

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(hoistedCommandMocks.constructed.mock.calls).toEqual([
      ["s-verb", undefined],
      ["s-article", SENTENCE_AFTER_VERB],
    ]);
  });

  it("rebases again when a second change lands in the same sentence", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    const noun = makeSuggestion("s-noun", "regalo", "obsequio", SENTENCE);
    const afterArticle = "El reloj y los audífonosy audífonos fueronfue un regalo de su madre.";
    applyReturnsParagraph("s-verb", SENTENCE, SENTENCE_AFTER_VERB);
    applyReturnsParagraph("s-article", SENTENCE_AFTER_VERB, afterArticle);

    await makeOrchestrator(SENTENCE).run([verb, article, noun]);

    expect(hoistedCommandMocks.constructed.mock.calls).toEqual([
      ["s-verb", undefined],
      ["s-article", SENTENCE_AFTER_VERB],
      ["s-noun", afterArticle],
    ]);
  });

  it("rebases only the part of the paragraph that the pending context covers", async () => {
    const paragraph = `Llegó tarde. ${SENTENCE} Nadie dijo nada.`;
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    applyReturnsParagraph(
      "s-verb",
      paragraph,
      `Llegó tarde. ${SENTENCE_AFTER_VERB} Nadie dijo nada.`
    );

    await makeOrchestrator(paragraph).run([verb, article]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith(
      "s-article",
      SENTENCE_AFTER_VERB
    );
  });

  it("leaves a context untouched when the change is in another sentence of the paragraph", async () => {
    const paragraph = `Nadie dijo nada. ${SENTENCE}`;
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const other = makeSuggestion("s-other", "Nadie", "Ninguno", "Nadie dijo nada.");
    applyReturnsParagraph("s-verb", paragraph, `Nadie dijo nada. ${SENTENCE_AFTER_VERB}`);

    await makeOrchestrator(paragraph).run([other, verb]);

    expect(hoistedCommandMocks.constructed.mock.calls).toEqual([
      ["s-verb", undefined],
      ["s-other", undefined],
    ]);
  });

  it("does not rebase a pending anchor that overlaps the changed text", async () => {
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    const comment = makeSuggestion("s-comment", "audífonos", undefined, SENTENCE);
    applyReturnsParagraph(
      "s-article",
      SENTENCE,
      "El reloj y los audífonosy audífonos fue un regalo de su madre."
    );

    await makeOrchestrator(SENTENCE).run([article, comment]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-comment", undefined);
  });

  it("does not rebase a pending anchor whose text the change replaced without keeping it", async () => {
    const article = makeSuggestion("s-article", "y audífonos", "y los cascos", SENTENCE);
    const comment = makeSuggestion("s-comment", "audífonos", undefined, SENTENCE);
    applyReturnsParagraph(
      "s-article",
      SENTENCE,
      "El reloj y los cascos fue un regalo de su madre."
    );

    await makeOrchestrator(SENTENCE).run([article, comment]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-comment", undefined);
  });

  it("rebases a context whose change left no deleted side, as with Track Changes off", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    const withoutDeletedSide = "El reloj y audífonos fueron un regalo de su madre.";
    applyReturnsParagraph("s-verb", SENTENCE, withoutDeletedSide);

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith(
      "s-article",
      withoutDeletedSide
    );
  });

  it("does not rebase when the change puts a copy of the pending anchor inside the changed text", async () => {
    const sentence = "Rita fue con ella.";
    const verb = makeSuggestion("s-verb", "fue", "fue con ella y volvió", sentence);
    const pronoun = makeSuggestion("s-pronoun", "ella", undefined, sentence);
    applyReturnsParagraph("s-verb", sentence, "Rita fue con ella y volviófue con ella.");

    await makeOrchestrator(sentence).run([verb, pronoun]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-pronoun", undefined);
  });

  it("does not rebase when the paragraph after the change has a shape it does not understand", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    applyReturnsParagraph("s-verb", SENTENCE, "Un párrafo que Word devolvió y no es el mismo.");

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-article", undefined);
  });

  it.each([
    [
      "the text before the change also differs",
      "El RELOJ y audífonos fueronfue un regalo de su madre.",
    ],
    [
      "the text after the change also differs",
      "El reloj y audífonos fueronfue un REGALO de su madre.",
    ],
    [
      "the suggested text is not where the anchor was",
      "El reloj y audífonos eranfue un regalo de su madre.",
    ],
  ])("does not rebase when %s", async (_case, paragraphAfter) => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    applyReturnsParagraph("s-verb", SENTENCE, paragraphAfter);

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-article", undefined);
  });

  it("does not rebase when the changed anchor could be either of two places", async () => {
    const sentence = "Dijo que que no.";
    const duplicate = makeSuggestion("s-duplicate", "que", "que", sentence);
    const negation = makeSuggestion("s-negation", "no", "nunca", sentence);
    applyReturnsParagraph("s-duplicate", sentence, "Dijo que que que no.");

    await makeOrchestrator(sentence).run([duplicate, negation]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-negation", undefined);
  });

  it("does not rebase when the apply reports no observed paragraph", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(hoistedCommandMocks.constructed).toHaveBeenLastCalledWith("s-article", undefined);
  });

  it("never modifies the caller's suggestions", async () => {
    const verb = makeSuggestion("s-verb", "fue", "fueron", SENTENCE);
    const article = makeSuggestion("s-article", "y audífonos", "y los audífonos", SENTENCE);
    const articleBefore = structuredClone(article);
    applyReturnsParagraph("s-verb", SENTENCE, SENTENCE_AFTER_VERB);

    await makeOrchestrator(SENTENCE).run([verb, article]);

    expect(article).toEqual(articleBefore);
  });
});

/** Makes the mocked apply of one suggestion report the paragraph before and after it. */
function applyReturnsParagraph(suggestionId: string, before: string, after: string): void {
  const previous = hoistedCommandMocks.execute.getMockImplementation();
  hoistedCommandMocks.execute.mockImplementation(async (suggestion) => {
    if (suggestion.id !== suggestionId) {
      return previous ? previous(suggestion) : { success: true, commandId: suggestion.id };
    }

    return {
      success: true,
      commandId: suggestion.id,
      mutationPatch: {
        suggestionId: suggestion.id,
        snapshotVersion: 1,
        originalText: before,
        updatedText: before,
        deltaLength: 0,
        affectedStart: 0,
        affectedEnd: 0,
        observedText: after,
      },
    };
  });
}

function makeOrchestrator(documentText: string): BatchApplyOrchestrator {
  return new BatchApplyOrchestrator({
    ensureTrackChangesActive: vi.fn().mockResolvedValue(false),
    getDocumentReviewState: vi.fn().mockResolvedValue({
      pendingStylisticArtifacts: 0,
      hasPendingStylisticArtifacts: false,
      trackChangesActive: true,
    }),
    deriveDocumentState: vi.fn().mockReturnValue("idle"),
    readDocumentText: vi.fn().mockResolvedValue(documentText),
  });
}

function makeSuggestion(
  id: string,
  anchor: string,
  suggestedText: string | undefined,
  context: string
): Suggestion {
  return {
    id,
    anchor,
    context,
    suggestedText,
    justification: "justification",
    category: "category",
    severity: "medium",
    type: suggestedText === undefined ? "comment-only" : "track-change",
  };
}
