import { describe, expect, it } from "vitest";

import type { ResultsPanelCardState } from "../../../ResultsPanelStore";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import { buildResultsPanelSections } from "../ResultsPanel.helpers";

/** Builds a suggestion with defaults overridden by the given fields. */
function makeSuggestion(overrides: Partial<Suggestion>): Suggestion {
  return {
    id: "s",
    context: "contexto",
    anchor: "de",
    suggestedText: "a",
    justification: "Régimen preposicional.",
    category: "gramática",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** Builds a card state with the given id and group. */
function card(id: string, cardGroup: ResultsPanelCardState["cardGroup"]): ResultsPanelCardState {
  return {
    cardGroup,
    feedbackComment: "",
    feedbackOpen: false,
    hideActions: cardGroup !== "active",
    isFailed: cardGroup === "failed",
    isNotFoundFailure: false,
    isResolving: false,
    state: "pending",
    suggestion: makeSuggestion({ id }),
  };
}

describe("buildResultsPanelSections", () => {
  it("titles each group with its count, in review order", () => {
    const sections = buildResultsPanelSections([
      card("a", "active"),
      card("b", "active"),
      card("c", "processed"),
      card("d", "failed"),
    ]);

    expect(sections.map(({ id, title, count }) => ({ id, title, count }))).toEqual([
      { id: "active", title: "Por revisar", count: 2 },
      { id: "processed", title: "Revisadas", count: 1 },
      { id: "failed", title: "No aplicadas", count: 1 },
    ]);
  });

  it("leaves out a title whose group has no cards", () => {
    const sections = buildResultsPanelSections([card("c", "processed"), card("d", "failed")]);

    expect(sections.map(({ title }) => title)).toEqual(["Revisadas", "No aplicadas"]);
  });

  it("has no sections without cards", () => {
    expect(buildResultsPanelSections([])).toEqual([]);
  });

  it("keeps each group's cards in their order", () => {
    const [section] = buildResultsPanelSections([card("x", "failed"), card("y", "failed")]);

    expect(section.cards.map((entry) => entry.suggestion.id)).toEqual(["x", "y"]);
  });
});
