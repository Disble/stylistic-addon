import { describe, expect, it } from "vitest";
import {
  isStructurallyValidOperationalWrapperIdentity,
  isValidOperationalReplaceIdentity,
  parseReplaceIdentityTitle,
} from "../ReplaceIdentityParser";
import {
  makeOperationalWrapperTitle,
  makeSuggestion,
} from "../../__tests__/WordAdapterActionTestHelper";

describe("ReplaceIdentityParser", () => {
  it("parses a persisted operational-wrapper title payload", () => {
    const title = makeOperationalWrapperTitle({
      suggestionId: "s-42",
      insertedTag: "stylistic:track-change:s-42",
      deletedValue: "texto original",
      anchorValue: "Contexto con texto original.",
    });

    const parsed = parseReplaceIdentityTitle(title);

    expect(parsed).toEqual({
      suggestionId: "s-42",
      version: "operational-wrapper-v1",
      insertedSideRef: {
        kind: "content-control",
        role: "inserted-side",
        value: "stylistic:track-change:s-42",
      },
      deletedSideRef: {
        kind: "anchor",
        role: "deleted-side",
        value: "texto original",
      },
      anchorRef: {
        kind: "anchor",
        role: "operational-anchor",
        value: "Contexto con texto original.",
      },
      groupId: "s-42",
      groupIndex: 0,
      groupSize: 1,
    });
  });

  it("returns null when the title has no Stylistic identity prefix", () => {
    expect(parseReplaceIdentityTitle("texto original")).toBeNull();
  });

  it("returns null when the title payload is malformed JSON", () => {
    expect(parseReplaceIdentityTitle('stylistic-meta-v2:{"broken":')).toBeNull();
  });

  it("accepts a valid operational-wrapper identity for the matching suggestion", () => {
    const suggestion = makeSuggestion({
      id: "s-42",
      anchor: "texto original",
      context: "Contexto con texto original.",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        insertedTag: `stylistic:${suggestion.type}:${suggestion.id}`,
        deletedValue: suggestion.anchor,
        anchorValue: suggestion.context,
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(true);
  });

  it("rejects identities whose deleted-side or anchor values drift", () => {
    const suggestion = makeSuggestion({
      id: "s-42",
      anchor: "texto original",
      context: "Contexto con texto original.",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        insertedTag: `stylistic:${suggestion.type}:${suggestion.id}`,
        deletedValue: "texto original con drift del host",
        anchorValue: "Contexto más largo rehidratado por Word.",
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(false);
  });

  it("rejects identities whose inserted-side tag does not match the suggestion", () => {
    const suggestion = makeSuggestion({ id: "s-42" });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        insertedTag: "stylistic:track-change:other",
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(false);
  });

  it("rejects identities whose deleted-side or anchor metadata is structurally empty", () => {
    const suggestion = makeSuggestion({
      id: "s-42",
      anchor: "texto original",
      context: "Contexto con texto original.",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        deletedValue: "",
        anchorValue: "",
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(false);
  });

  it("accepts delete-only operational identities without inserted-side metadata", () => {
    const suggestion = makeSuggestion({
      id: "s-delete",
      anchor: " a pesar de eso",
      context: "No obstante, siguió sosteniéndola del brazo a pesar de eso.",
      suggestedText: "",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        trackChangeSubtype: "delete-only",
        deleteValue: suggestion.anchor,
        anchorValue: suggestion.context,
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(true);
  });

  it("accepts formatting operational identities bound to the format-side tag", () => {
    const suggestion = makeSuggestion({
      id: "s-format",
      anchor: "post mortem",
      context: "Ese era el inicio del post mortem reportado por PRIME.",
      suggestedText: "*post mortem*",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        trackChangeSubtype: "formatting",
        formatTag: `stylistic:${suggestion.type}:${suggestion.id}`,
        anchorValue: suggestion.context,
      })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(true);
  });

  it("returns null for a missing title or a prefix without payload", () => {
    expect(parseReplaceIdentityTitle(undefined)).toBeNull();
    expect(parseReplaceIdentityTitle("stylistic-meta-v2:")).toBeNull();
  });

  it("treats an insertion identity as a replace-shaped wrapper", () => {
    const suggestion = makeSuggestion({
      id: "s-ins",
      anchor: "",
      suggestedText: "nuevo",
      context: "Contexto.",
    });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: suggestion.id,
        insertedTag: `stylistic:${suggestion.type}:${suggestion.id}`,
        deletedValue: "",
        anchorValue: suggestion.context,
      })
    );

    expect(isValidOperationalReplaceIdentity(null, suggestion)).toBe(false);
    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(true);
  });

  it("rejects an identity whose persisted subtype differs from the suggestion subtype", () => {
    const suggestion = makeSuggestion({ id: "s-1" });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({ trackChangeSubtype: "formatting" })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(false);
  });

  it("rejects an identity whose group position is outside its group", () => {
    const suggestion = makeSuggestion({ id: "s-1" });
    const identity = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({ groupIndex: 1, groupSize: 1 })
    );

    expect(isValidOperationalReplaceIdentity(identity, suggestion)).toBe(false);
  });

  it("rejects delete-only and formatting identities whose side refs do not match", () => {
    const deleteSuggestion = makeSuggestion({ id: "s-d", anchor: "sobra", suggestedText: "" });
    const wrongDelete = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: "s-d",
        trackChangeSubtype: "delete-only",
        deleteValue: "otro",
        anchorValue: deleteSuggestion.context,
      })
    );
    const formatSuggestion = makeSuggestion({
      id: "s-f",
      anchor: "clave",
      suggestedText: "*clave*",
    });
    const wrongFormat = parseReplaceIdentityTitle(
      makeOperationalWrapperTitle({
        suggestionId: "s-f",
        trackChangeSubtype: "formatting",
        formatTag: "stylistic:track-change:other",
        anchorValue: formatSuggestion.context,
      })
    );

    expect(isValidOperationalReplaceIdentity(wrongDelete, deleteSuggestion)).toBe(false);
    expect(isValidOperationalReplaceIdentity(wrongFormat, formatSuggestion)).toBe(false);
  });
});

describe("isStructurallyValidOperationalWrapperIdentity", () => {
  /** Parses a wrapper title built from the given options. */
  const parse = (options: Parameters<typeof makeOperationalWrapperTitle>[0]) =>
    parseReplaceIdentityTitle(makeOperationalWrapperTitle(options));

  it("rejects a missing identity and broken common structure", () => {
    expect(isStructurallyValidOperationalWrapperIdentity(null)).toBe(false);
    expect(isStructurallyValidOperationalWrapperIdentity(parse({ suggestionId: " " }))).toBe(false);
    expect(isStructurallyValidOperationalWrapperIdentity(parse({ anchorValue: " " }))).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(parse({ groupIndex: 2, groupSize: 1 }))
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(parse({ overrides: { version: "legacy" } }))
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({ overrides: { anchorRef: { kind: "anchor", role: "other", value: "x" } } })
      )
    ).toBe(false);
  });

  it("accepts a well-formed replace wrapper and rejects incomplete side refs", () => {
    expect(isStructurallyValidOperationalWrapperIdentity(parse({}))).toBe(true);
    expect(isStructurallyValidOperationalWrapperIdentity(parse({ deletedValue: " " }))).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          overrides: { insertedSideRef: { kind: "anchor", role: "inserted-side", value: "x" } },
        })
      )
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          overrides: { insertedSideRef: { kind: "content-control", role: "other", value: "x" } },
        })
      )
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          overrides: {
            insertedSideRef: { kind: "content-control", role: "inserted-side", value: " " },
          },
        })
      )
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({ overrides: { deletedSideRef: { kind: "anchor", role: "other", value: "x" } } })
      )
    ).toBe(false);
  });

  it("validates delete-only wrappers by their delete-side ref", () => {
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({ trackChangeSubtype: "delete-only", deleteValue: "sobra" })
      )
    ).toBe(true);
    expect(
      isStructurallyValidOperationalWrapperIdentity(parse({ trackChangeSubtype: "delete-only" }))
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          trackChangeSubtype: "delete-only",
          overrides: { deletedSideRef: { kind: "anchor", role: "delete-side", value: " " } },
        })
      )
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          trackChangeSubtype: "delete-only",
          overrides: {
            deletedSideRef: { kind: "content-control", role: "delete-side", value: "x" },
          },
        })
      )
    ).toBe(false);
  });

  it("validates formatting wrappers by their format-side ref", () => {
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({ trackChangeSubtype: "formatting", formatTag: "stylistic:track-change:s-1" })
      )
    ).toBe(true);
    expect(
      isStructurallyValidOperationalWrapperIdentity(parse({ trackChangeSubtype: "formatting" }))
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          trackChangeSubtype: "formatting",
          overrides: { formatSideRef: { kind: "content-control", role: "other", value: "x" } },
        })
      )
    ).toBe(false);
    expect(
      isStructurallyValidOperationalWrapperIdentity(
        parse({
          trackChangeSubtype: "formatting",
          overrides: {
            formatSideRef: { kind: "content-control", role: "format-side", value: " " },
          },
        })
      )
    ).toBe(false);
  });
});
