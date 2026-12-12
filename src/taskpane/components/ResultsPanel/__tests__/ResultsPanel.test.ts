import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { beforeEach, describe, expect, it, vi } from "vitest";

import type { ResultsPanelCardState } from "../../../ResultsPanelStore";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";
import { buildResultsPanelSections } from "../ResultsPanel.helpers";

/** Mutable hook state the mocked useResultsPanel returns. */
const hookState = vi.hoisted(() => ({ view: {} as Record<string, unknown> }));

vi.mock("../ResultsPanel.hooks", () => ({ useResultsPanel: () => hookState.view }));

import { ResultsPanel } from "../ResultsPanel";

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
    ...(cardGroup === "failed"
      ? {
          failure: {
            suggestion: makeSuggestion({ id }),
            reason: "command-error" as const,
            message: "falló",
          },
        }
      : {}),
  };
}

/** Sets the mocked hook view for the cards and renders the panel to static markup. */
function show(cards: ResultsPanelCardState[], extra: Record<string, unknown> = {}): string {
  hookState.view = {
    acceptSuggestion: vi.fn(),
    activeFilter: "all",
    cards,
    classes: {},
    counts: { all: cards.length, high: 0, medium: 0, low: 0, accepted: 0, rejected: 0, failed: 0 },
    discardFailures: vi.fn(),
    discardSuggestion: vi.fn(),
    isWordSlow: false,
    navigateToSuggestion: vi.fn(),
    rejectSuggestion: vi.fn(),
    sections: buildResultsPanelSections(cards),
    setFeedbackComment: vi.fn(),
    setFilter: vi.fn(),
    summaryText: "",
    toast: undefined,
    toggleFeedback: vi.fn(),
    visible: true,
    visibleCards: cards,
    ...extra,
  };
  return renderToStaticMarkup(React.createElement(ResultsPanel));
}

describe("ResultsPanel sections", () => {
  beforeEach(() => {
    hookState.view = {};
  });

  it("titles each group with its count, and only the groups that have cards", () => {
    const markup = show([card("a", "active"), card("b", "active"), card("f", "failed")]);

    expect(markup).toContain("Por revisar");
    expect(markup).toContain('data-testid="results-section-title-active"');
    expect(markup).toContain('data-testid="results-section-count-active">2<');
    expect(markup).toContain("No aplicadas");
    expect(markup).toContain('data-testid="results-section-count-failed">1<');
    expect(markup).not.toContain("Revisadas");
  });

  it("offers Descartar todas only in the not-applied title", () => {
    const markup = show([card("a", "active"), card("f", "failed")]);

    expect(markup.match(/Descartar todas/g)).toHaveLength(1);
    expect(markup.indexOf("Descartar todas")).toBeGreaterThan(markup.indexOf("No aplicadas"));
  });

  it("offers Descartar on each not-applied card and on no other", () => {
    const markup = show([card("a", "active"), card("p", "processed"), card("f", "failed")]);

    expect(markup.match(/data-action="discard"/g)).toHaveLength(1);
    expect(markup).toContain('data-suggestion-id="f"');
  });

  it("shows the toast with its action over the list", () => {
    const markup = show([card("a", "active")], {
      toast: {
        id: 1,
        message: "1 sugerencia descartada",
        action: { label: "Deshacer", run: vi.fn() },
      },
    });

    expect(markup).toContain("1 sugerencia descartada");
    expect(markup).toContain("Deshacer");
  });

  it("shows no toast when there is none", () => {
    expect(show([card("a", "active")])).not.toContain("review-toast");
  });
});
