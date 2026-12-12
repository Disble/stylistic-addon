import { beforeEach, describe, expect, it, vi } from "vitest";
import type { ResultsPanelCardState } from "../../../ResultsPanelStore";

/** Mutable store states and command spies the mocked stores expose to the hook. */
const stores = vi.hoisted(() => ({
  panel: {} as Record<string, unknown>,
  queue: { isWordSlow: false },
  commands: {
    acceptResultsPanelSuggestion: vi.fn(),
    discardResultsPanelFailures: vi.fn(),
    discardResultsPanelSuggestion: vi.fn(),
    navigateResultsPanelSuggestion: vi.fn(),
    rejectResultsPanelSuggestion: vi.fn(),
    setResultsPanelFeedbackComment: vi.fn(),
    setResultsPanelFilter: vi.fn(),
    toggleResultsPanelFeedback: vi.fn(),
  },
}));

vi.mock("../../../ResultsPanelStore", () => ({
  ...stores.commands,
  useResultsPanelStore: () => stores.panel,
}));

vi.mock("../../../ResolutionQueueStore", () => ({
  useResolutionQueueStore: (selector: (state: typeof stores.queue) => unknown) =>
    selector(stores.queue),
}));

vi.mock("../ResultsPanel.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useResultsPanelStyles: () => styleSlots() };
});

import { useResultsPanel } from "../ResultsPanel.hooks";

/** Builds a minimal card of the given group, high severity when asked. */
function card(
  id: string,
  cardGroup: ResultsPanelCardState["cardGroup"],
  severity: "high" | "low" = "low"
): ResultsPanelCardState {
  return {
    cardGroup,
    feedbackComment: "",
    feedbackOpen: false,
    hideActions: false,
    isFailed: false,
    isNotFoundFailure: false,
    isResolving: false,
    state: "pending",
    suggestion: {
      id,
      context: "contexto",
      anchor: "de",
      suggestedText: "a",
      justification: "porque",
      category: "gramática",
      severity,
      type: "track-change",
    },
  };
}

describe("useResultsPanel", () => {
  beforeEach(() => {
    stores.queue = { isWordSlow: false };
    stores.panel = {
      activeFilter: "all",
      cards: [card("a", "active", "high"), card("b", "active"), card("c", "processed")],
      summaryText: "3 sugerencias",
      toast: undefined,
      visible: true,
    };
    for (const command of Object.values(stores.commands)) {
      command.mockReset();
    }
  });

  it("passes the store state through with the classes", () => {
    const view = useResultsPanel();

    expect(view).toMatchObject({
      activeFilter: "all",
      summaryText: "3 sugerencias",
      toast: undefined,
      visible: true,
      isWordSlow: false,
    });
    expect(view.cards).toBe(stores.panel.cards);
    expect(view.classes.root).toBe("root");
    expect(view.classes.sectionCount).toBe("sectionCount");
  });

  it("counts the chips and shows every card, grouped in sections, under the all filter", () => {
    const view = useResultsPanel();

    expect(view.counts.all).toBe(3);
    expect(view.counts.high).toBe(1);
    expect(view.visibleCards).toHaveLength(3);
    expect(view.sections.map((section) => [section.id, section.count])).toEqual([
      ["active", 2],
      ["processed", 1],
    ]);
  });

  it("narrows the visible cards and sections to the active filter", () => {
    stores.panel = { ...stores.panel, activeFilter: "high" };

    const view = useResultsPanel();

    expect(view.visibleCards.map((visible) => visible.suggestion.id)).toEqual(["a"]);
    expect(view.sections.map((section) => section.id)).toEqual(["active"]);
  });

  it("reports when Word is slow", () => {
    stores.queue = { isWordSlow: true };

    expect(useResultsPanel().isWordSlow).toBe(true);
  });

  it("hands out the store commands for the card and chip actions", () => {
    const view = useResultsPanel();

    expect(view.acceptSuggestion).toBe(stores.commands.acceptResultsPanelSuggestion);
    expect(view.discardFailures).toBe(stores.commands.discardResultsPanelFailures);
    expect(view.discardSuggestion).toBe(stores.commands.discardResultsPanelSuggestion);
    expect(view.navigateToSuggestion).toBe(stores.commands.navigateResultsPanelSuggestion);
    expect(view.rejectSuggestion).toBe(stores.commands.rejectResultsPanelSuggestion);
    expect(view.setFeedbackComment).toBe(stores.commands.setResultsPanelFeedbackComment);
    expect(view.setFilter).toBe(stores.commands.setResultsPanelFilter);
    expect(view.toggleFeedback).toBe(stores.commands.toggleResultsPanelFeedback);
  });
});
