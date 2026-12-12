import { describe, expect, it } from "vitest";

import { addressSuggestions } from "../addressSuggestions";
import type { DocumentSnapshot } from "../../DocumentSnapshot.types";
import type { Suggestion } from "../../../suggestion/Suggestion.types";

/** Builds a suggestion fixture, overridable per test. */
function suggestion(overrides: Partial<Suggestion> & Pick<Suggestion, "id">): Suggestion {
  return {
    context: "",
    anchor: "",
    suggestedText: "",
    justification: "why",
    category: "Estilo",
    severity: "low",
    type: "track-change",
    ...overrides,
  };
}

/** Builds a document snapshot with one paragraph per given text. */
function snapshotOf(...texts: string[]): DocumentSnapshot {
  return {
    paragraphs: texts.map((text, index) => ({
      key: `p${index}`,
      text,
      indented: false,
      pendingChanges: false,
    })),
  };
}

describe("addressSuggestions", () => {
  it("rule 1: refuses an empty anchor as a command error", () => {
    const refused = suggestion({ id: "s1", context: "Hola mundo", anchor: "" });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [refused]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: refused,
        reason: "command-error",
        message: "Insert-only suggestions require anchor text",
      },
    ]);
  });

  it("rule 2: refuses a track change whose replacement holds a line break", () => {
    const refused = suggestion({
      id: "s1",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: "a\nb",
    });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [refused]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: refused,
        reason: "unsupported-paragraph-edit",
        message: "Los cambios entre párrafos aún no se pueden aplicar.",
      },
    ]);
  });

  it("rule 2: does not apply to comment-only suggestions", () => {
    const comment = suggestion({
      id: "s1",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: "a\nb",
      type: "comment-only",
    });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [comment]);

    expect(result.failures).toEqual([]);
    expect(result.addressed).toEqual([
      {
        suggestion: comment,
        address: { paragraphKey: "p0", offset: 5, length: 5 },
        targetText: "mundo",
      },
    ]);
  });

  it("rule 3: addresses a context found exactly, relative to its paragraph", () => {
    const first = suggestion({ id: "s1", context: "Segundo párrafo aquí", anchor: "párrafo" });

    const result = addressSuggestions(snapshotOf("Primero", "Segundo párrafo aquí"), [first]);

    expect(result.failures).toEqual([]);
    expect(result.addressed).toEqual([
      {
        suggestion: first,
        address: { paragraphKey: "p1", offset: 8, length: 7 },
        targetText: "párrafo",
      },
    ]);
  });

  it("rule 3: addresses a context found only ignoring whitespace, with the document's text", () => {
    const loose = suggestion({ id: "s1", context: "Hola  mundo cruel", anchor: "mundo cruel" });

    const result = addressSuggestions(snapshotOf("Hola mundo cruel"), [loose]);

    expect(result.failures).toEqual([]);
    expect(result.addressed).toEqual([
      {
        suggestion: loose,
        address: { paragraphKey: "p0", offset: 5, length: 11 },
        targetText: "mundo cruel",
      },
    ]);
  });

  it("rule 3: a context that is nowhere is not-found at the context stage", () => {
    const missing = suggestion({ id: "s1", context: "No existe", anchor: "existe" });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [missing]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: missing,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      },
    ]);
  });

  it("rule 3: a context found twice is ambiguous", () => {
    const twice = suggestion({ id: "s1", context: "mismo texto", anchor: "texto" });

    const result = addressSuggestions(snapshotOf("mismo texto", "mismo texto"), [twice]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: twice,
        reason: "ambiguous",
        message: "El texto aparece varias veces en el párrafo.",
      },
    ]);
  });

  it("rule 4: an anchor missing from its context is not-found at the anchor stage", () => {
    const missing = suggestion({ id: "s1", context: "Hola mundo", anchor: "luna" });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [missing]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: missing,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "anchor" },
      },
    ]);
  });

  it("rule 4: an anchor found twice in its context is ambiguous", () => {
    const twice = suggestion({ id: "s1", context: "la casa y la mesa", anchor: "la" });

    const result = addressSuggestions(snapshotOf("la casa y la mesa"), [twice]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: twice,
        reason: "ambiguous",
        message: "El texto aparece varias veces en el párrafo.",
      },
    ]);
  });

  it("rule 5: an anchor across two paragraphs is an unsupported paragraph edit", () => {
    const across = suggestion({
      id: "s1",
      context: "uno\n\ndos",
      anchor: "uno\n\ndos",
      suggestedText: "x",
    });

    const result = addressSuggestions(snapshotOf("uno", "dos"), [across]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: across,
        reason: "unsupported-paragraph-edit",
        message: "Los cambios entre párrafos aún no se pueden aplicar.",
      },
    ]);
  });

  it("rule 5: an anchor on the tab added for indentation is an unsupported paragraph edit", () => {
    const onTab = suggestion({ id: "s1", context: "\tHola", anchor: "\t" });
    const snapshot: DocumentSnapshot = {
      paragraphs: [{ key: "p0", text: "Hola", indented: true, pendingChanges: false }],
    };

    const result = addressSuggestions(snapshot, [onTab]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: onTab,
        reason: "unsupported-paragraph-edit",
        message: "Los cambios entre párrafos aún no se pueden aplicar.",
      },
    ]);
  });

  it("rule 5: an anchor after the added tab is addressed relative to the paragraph's own text", () => {
    const afterTab = suggestion({ id: "s1", context: "\tHola mundo", anchor: "mundo" });
    const snapshot: DocumentSnapshot = {
      paragraphs: [{ key: "p0", text: "Hola mundo", indented: true, pendingChanges: false }],
    };

    const result = addressSuggestions(snapshot, [afterTab]);

    expect(result.failures).toEqual([]);
    expect(result.addressed).toEqual([
      {
        suggestion: afterTab,
        address: { paragraphKey: "p0", offset: 5, length: 5 },
        targetText: "mundo",
      },
    ]);
  });

  it("rule 6: a second suggestion on the same span is a conflict", () => {
    const first = suggestion({ id: "s1", context: "Hola mundo", anchor: "mundo" });
    const second = suggestion({
      id: "s2",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: "luna",
    });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [first, second]);

    expect(result.addressed).toEqual([
      {
        suggestion: first,
        address: { paragraphKey: "p0", offset: 5, length: 5 },
        targetText: "mundo",
      },
    ]);
    expect(result.failures).toEqual([
      {
        suggestion: second,
        reason: "conflict",
        message: "En conflicto con otra sugerencia del mismo texto.",
      },
    ]);
  });

  it("rule 6: two suggestions that do not overlap are both addressed", () => {
    const first = suggestion({ id: "s1", context: "Hola mundo cruel", anchor: "Hola" });
    const second = suggestion({ id: "s2", context: "Hola mundo cruel", anchor: "cruel" });

    const result = addressSuggestions(snapshotOf("Hola mundo cruel"), [first, second]);

    expect(result.failures).toEqual([]);
    expect(result.addressed).toEqual([
      {
        suggestion: first,
        address: { paragraphKey: "p0", offset: 0, length: 4 },
        targetText: "Hola",
      },
      {
        suggestion: second,
        address: { paragraphKey: "p0", offset: 11, length: 5 },
        targetText: "cruel",
      },
    ]);
  });

  it("rule 6: a refused suggestion never blocks a later one", () => {
    const refused = suggestion({
      id: "s1",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: "a\nb",
    });
    const later = suggestion({
      id: "s2",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: "luna",
    });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [refused, later]);

    expect(result.failures.map((failure) => failure.suggestion.id)).toEqual(["s1"]);
    expect(result.addressed.map((entry) => entry.suggestion.id)).toEqual(["s2"]);
  });
});

describe("addressSuggestions edge inputs", () => {
  it("rule 3: an empty context is not-found at the context stage", () => {
    const empty = suggestion({ id: "s1", context: "", anchor: "mundo" });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [empty]);

    expect(result.addressed).toEqual([]);
    expect(result.failures).toEqual([
      {
        suggestion: empty,
        reason: "not-found",
        message: "Anchor no encontrado en el contexto",
        locateFailure: { stage: "context" },
      },
    ]);
  });

  it("rule 2: a track change without replacement text is not a paragraph edit", () => {
    const deletion = suggestion({
      id: "s1",
      context: "Hola mundo",
      anchor: "mundo",
      suggestedText: undefined,
    });

    const result = addressSuggestions(snapshotOf("Hola mundo"), [deletion]);

    expect(result.failures).toEqual([]);
    expect(result.addressed.map((entry) => entry.targetText)).toEqual(["mundo"]);
  });
});
