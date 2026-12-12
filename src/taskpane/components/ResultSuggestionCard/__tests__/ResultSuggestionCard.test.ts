import { describe, expect, it, vi } from "vitest";
import {
  findByTestId,
  findElements,
  getByTestId,
  type AnyElement,
} from "../../../__tests__/ElementTreeTestHelper";

vi.mock("../ResultSuggestionCard.styles", async () => {
  const { styleSlots } = await import("../../../__tests__/StyleSlotsTestHelper");
  return { useResultSuggestionCardStyles: () => styleSlots() };
});

import type { ResultsPanelCardState } from "../../../ResultsPanelStore";
import { ResultSuggestionCard } from "../ResultSuggestionCard";

/** Builds a pending, track-change card; any field can be overridden. */
function makeCard(overrides: Partial<ResultsPanelCardState> = {}): ResultsPanelCardState {
  return {
    cardGroup: "active",
    feedbackComment: "",
    feedbackOpen: false,
    hideActions: false,
    isFailed: false,
    isNotFoundFailure: false,
    isResolving: false,
    state: "pending",
    suggestion: {
      id: "s1",
      context: "contexto",
      anchor: "de",
      suggestedText: "a",
      justification: "Régimen preposicional.",
      category: "gramática",
      severity: "high",
      type: "track-change",
    },
    ...overrides,
  };
}

/** Renders the card with spy callbacks and returns the tree and the spies. */
function render(card: ResultsPanelCardState) {
  const handlers = {
    onAccept: vi.fn().mockResolvedValue(undefined),
    onDiscard: vi.fn(),
    onFeedbackCommentChange: vi.fn(),
    onNavigate: vi.fn().mockResolvedValue(undefined),
    onReject: vi.fn().mockResolvedValue(undefined),
    onToggleFeedback: vi.fn(),
  };
  const view = ResultSuggestionCard({ card, ...handlers }) as AnyElement;
  return { view, ...handlers };
}

/** Finds the button of the card carrying the given `data-action`. */
function action(view: AnyElement, name: string): AnyElement {
  const [button] = findElements(view, (element) => element.props["data-action"] === name);
  return button;
}

describe("ResultSuggestionCard", () => {
  it("describes a pending suggestion: category, severity, diff and the justification", () => {
    const { view } = render(makeCard());
    expect(view.props["data-card-state"]).toBe("pending");
    expect(view.props["data-category-accent"]).toBe("grammar");
    expect(view.props["data-severity"]).toBe("high");
    expect(view.props["data-suggestion-id"]).toBe("s1");
    expect(getByTestId(view, "card-category-pill").props.children).toBe("gramática");
    expect(getByTestId(view, "card-severity-indicator").props["aria-label"]).toBe("Severidad alta");
    expect(getByTestId(view, "card-diff")).toBeDefined();
    expect(findByTestId(view, "card-comment-badge")).toHaveLength(0);
    expect(findByTestId(view, "card-status-icon-pending")).toHaveLength(0);
  });

  it("navigates to the suggestion when its text area is clicked", () => {
    const { view, onNavigate } = render(makeCard());
    const [area] = findElements(
      view,
      (element) => element.props["aria-label"] === "Ir a la sugerencia en el documento"
    );

    area.props.onClick();

    expect(onNavigate).toHaveBeenCalledWith("s1");
  });

  it("accepts, rejects and toggles the feedback of a pending card", () => {
    const { view, onAccept, onReject, onToggleFeedback } = render(makeCard());

    action(view, "accept").props.onClick();
    action(view, "reject").props.onClick();
    getByTestId(view, "card-feedback-toggle").props.onClick();

    expect(action(view, "accept").props["aria-label"]).toBe("Aceptar sugerencia");
    expect(action(view, "reject").props["aria-label"]).toBe("Rechazar sugerencia");
    expect(onAccept).toHaveBeenCalledWith("s1");
    expect(onReject).toHaveBeenCalledWith("s1");
    expect(onToggleFeedback).toHaveBeenCalledWith("s1");
  });

  it("disables accept and reject while Word resolves the card", () => {
    const { view } = render(makeCard({ isResolving: true }));

    expect(action(view, "accept").props.disabled).toBe(true);
    expect(action(view, "reject").props.disabled).toBe(true);
    expect(findByTestId(view, "card-confirming")).toHaveLength(0);
  });

  it("opens the feedback textarea and reports what the author writes", () => {
    const { view, onFeedbackCommentChange } = render(
      makeCard({ feedbackOpen: true, feedbackComment: "Ya" })
    );
    const textarea = getByTestId(view, "card-feedback-textarea");

    textarea.props.onChange({}, { value: "Ya lo vi" });

    expect(textarea.props.value).toBe("Ya");
    expect(getByTestId(view, "card-feedback-toggle").props["aria-label"]).toBe("Cerrar feedback");
    expect(onFeedbackCommentChange).toHaveBeenCalledWith("s1", "Ya lo vi");
  });

  it("keeps the feedback closed by default", () => {
    const { view } = render(makeCard());

    expect(findByTestId(view, "card-feedback-textarea")).toHaveLength(0);
    expect(getByTestId(view, "card-feedback-toggle").props["aria-label"]).toBe("Dejar feedback");
  });

  it("presents a comment-only suggestion as a comment without a diff", () => {
    const base = makeCard();
    const { view } = render(makeCard({ suggestion: { ...base.suggestion, type: "comment-only" } }));

    expect(getByTestId(view, "card-comment-badge")).toBeDefined();
    expect(findByTestId(view, "card-diff")).toHaveLength(0);
    expect(action(view, "accept").props.children).toBe("Entendido");
    expect(action(view, "reject").props.children).toBe("Ignorar");
    expect(action(view, "accept").props["aria-label"]).toBe("Marcar comentario como entendido");
    expect(action(view, "reject").props["aria-label"]).toBe("Ignorar comentario");
  });

  it("marks a settled card with its status icon and hides its actions", () => {
    const { view } = render(makeCard({ state: "accepted", hideActions: true }));

    expect(getByTestId(view, "card-status-icon-accepted").props["aria-label"]).toBe(
      "Sugerencia aceptada"
    );
    expect(
      findElements(view, (element) => element.props["data-action"] !== undefined)
    ).toHaveLength(0);
  });

  it("shows a confirming spinner instead of actions while a hidden-action card resolves", () => {
    const { view } = render(makeCard({ isResolving: true, hideActions: true }));

    expect(getByTestId(view, "card-confirming")).toBeDefined();
    expect(action(view, "accept")).toBeUndefined();
  });

  it("shows navigation and resolution notes when present", () => {
    const { view } = render(
      makeCard({ navigationNote: "No se pudo ir.", resolutionNote: "Revisa en Word." })
    );
    const notes = findElements(view, (element) => element.props.className === "note").map(
      (note) => note.props.children
    );

    expect(notes).toEqual(["No se pudo ir.", "Revisa en Word."]);
  });

  it("explains a not-found suggestion and offers to discard it", () => {
    const base = makeCard();
    const failure = { suggestion: base.suggestion, reason: "not-found" as const, message: "x" };
    const { view, onDiscard } = render(
      makeCard({
        failure,
        isFailed: true,
        isNotFoundFailure: true,
        hideActions: true,
        cardGroup: "failed",
      })
    );
    const [label] = findElements(view, (element) => element.props.className === "failureLabel");

    expect(label.props.children).toBe('No encontrado: "de"');
    expect(
      findElements(view, (element) => element.props.className === "failureDetail")
    ).toHaveLength(0);
    expect(findByTestId(view, "card-severity-indicator")).toHaveLength(0);
    expect(getByTestId(view, "card-status-icon-not-found")).toBeDefined();

    action(view, "discard").props.onClick();

    expect(onDiscard).toHaveBeenCalledWith("s1");
  });

  it("explains a suggestion that could not be applied, with the reason", () => {
    const base = makeCard();
    const failure = {
      suggestion: base.suggestion,
      reason: "command-error" as const,
      message: "Word rechazó el cambio",
    };
    const { view } = render(
      makeCard({ failure, isFailed: true, hideActions: true, cardGroup: "failed" })
    );
    const [label] = findElements(view, (element) => element.props.className === "failureLabel");
    const [detail] = findElements(view, (element) => element.props.className === "failureDetail");

    expect(label.props.children).toBe('No se pudo aplicar: "de"');
    expect(detail.props.children).toEqual(expect.any(String));
    expect(getByTestId(view, "card-status-icon-failed")).toBeDefined();
  });
});
