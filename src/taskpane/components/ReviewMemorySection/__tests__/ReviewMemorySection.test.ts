import * as React from "react";
import { describe, expect, it, vi } from "vitest";

vi.mock("@fluentui/react-components", () => ({
  Button: (props: Record<string, unknown>) => React.createElement("button", props),
  Spinner: (props: Record<string, unknown>) => React.createElement("spinner", props),
}));

vi.mock("../ReviewMemorySection.hooks", () => ({
  useReviewMemorySection: vi.fn(),
}));

import { ReviewMemorySection } from "../ReviewMemorySection";
import { REVIEW_MEMORY_INITIAL_STATE } from "../ReviewMemorySection.constants";
import { useReviewMemorySection } from "../ReviewMemorySection.hooks";
import type {
  ReviewMemorySectionState,
  ReviewMemorySectionViewModel,
} from "../ReviewMemorySection.types";

/** Rendered element whose props are inspected loosely by the tests. */
type AnyElement = React.ReactElement<Record<string, any>>;

/** Builds a view model and its spy handlers from a partial state. */
function makeViewModel(state: Partial<ReviewMemorySectionState> = {}) {
  const handlers = { onRequestClear: vi.fn(), onConfirm: vi.fn(), onCancel: vi.fn() };
  const viewModel: ReviewMemorySectionViewModel = {
    classes: {
      root: "root",
      title: "title",
      description: "description",
      button: "button",
      confirmation: "confirmation",
      warning: "warning",
      actions: "actions",
      message: "message",
    },
    state: { ...REVIEW_MEMORY_INITIAL_STATE, ...state },
    ...handlers,
  };
  vi.mocked(useReviewMemorySection).mockReturnValue(viewModel);
  return handlers;
}

/** Renders the section with the given disabled flag. */
function render(isDisabled = false): AnyElement {
  return ReviewMemorySection({
    isDisabled,
    onHasPending: vi.fn(),
    onClear: vi.fn(),
  }) as AnyElement;
}

/** Finds every element in the tree carrying the given test id. */
function findAll(node: React.ReactNode, testId: string): AnyElement[] {
  const found: AnyElement[] = [];
  const visit = (child: React.ReactNode): void => {
    if (!React.isValidElement<Record<string, any>>(child)) return;
    if (child.props["data-testid"] === testId) found.push(child);
    React.Children.forEach(child.props.children as React.ReactNode, visit);
  };
  visit(node);
  return found;
}

/** Concatenates the text content of a node tree. */
function textOf(node: React.ReactNode): string {
  if (typeof node === "string" || typeof node === "number") return String(node);
  if (!React.isValidElement<Record<string, any>>(node)) return "";
  return React.Children.toArray(node.props.children as React.ReactNode)
    .map(textOf)
    .join("");
}

describe("ReviewMemorySection", () => {
  it("renders the title, the description and the clear button", () => {
    makeViewModel();
    const view = render();

    expect(textOf(view)).toContain("Memoria de revisión");
    expect(textOf(view)).toContain(
      "Este documento guarda las sugerencias de tus análisis para que puedas retomar la revisión donde la dejaste."
    );
    const [button] = findAll(view, "review-memory-clear-button");
    expect(textOf(button)).toBe("Borrar la memoria de revisión");
    expect(button.props.disabled).toBe(false);
    expect(findAll(view, "review-memory-confirmation")).toHaveLength(0);
  });

  it("starts the flow from the clear button", () => {
    const handlers = makeViewModel();
    const [button] = findAll(render(), "review-memory-clear-button");

    button.props.onClick();

    expect(handlers.onRequestClear).toHaveBeenCalledOnce();
  });

  it("asks for confirmation without the warning when nothing is pending", () => {
    makeViewModel({ step: "confirming", hasPending: false });
    const view = render();

    const [confirmation] = findAll(view, "review-memory-confirmation");
    expect(textOf(confirmation)).toContain("¿Borrar la memoria de revisión de este documento?");
    expect(findAll(view, "review-memory-pending-warning")).toHaveLength(0);
    expect(findAll(view, "review-memory-clear-button")).toHaveLength(0);
  });

  it("adds the pending warning to the confirmation when suggestions are pending", () => {
    makeViewModel({ step: "confirming", hasPending: true });
    const [warning] = findAll(render(), "review-memory-pending-warning");

    expect(textOf(warning)).toBe(
      "Quedan sugerencias pendientes: sus tarjetas no volverán al abrir el panel. Sus cambios seguirán en Word y podrás resolverlos desde Revisar."
    );
  });

  it("wires the Borrar and Cancelar buttons", () => {
    const handlers = makeViewModel({ step: "confirming" });
    const view = render();
    const [confirm] = findAll(view, "review-memory-confirm-button");
    const [cancel] = findAll(view, "review-memory-cancel-button");

    expect(textOf(confirm)).toBe("Borrar");
    expect(textOf(cancel)).toBe("Cancelar");
    confirm.props.onClick();
    cancel.props.onClick();
    expect(handlers.onConfirm).toHaveBeenCalledOnce();
    expect(handlers.onCancel).toHaveBeenCalledOnce();
  });

  it("disables both buttons and shows a spinner while clearing", () => {
    makeViewModel({ step: "clearing", hasPending: true });
    const view = render();

    expect(findAll(view, "review-memory-confirm-button")[0].props.disabled).toBe(true);
    expect(findAll(view, "review-memory-cancel-button")[0].props.disabled).toBe(true);
    expect(findAll(view, "review-memory-confirm-button")[0].props.icon).toBeDefined();
  });

  it("disables the clear button and shows a spinner while checking for pending suggestions", () => {
    makeViewModel({ step: "checking" });
    const view = render();

    expect(findAll(view, "review-memory-clear-button")[0].props.disabled).toBe(true);
    expect(findAll(view, "review-memory-clear-button")[0].props.icon).toBeDefined();
  });

  it("shows the success and failure messages", () => {
    makeViewModel({ outcome: "success" });
    expect(textOf(findAll(render(), "review-memory-message")[0])).toBe("Memoria borrada.");

    makeViewModel({ outcome: "failure" });
    expect(textOf(findAll(render(), "review-memory-message")[0])).toBe(
      "No se pudo borrar la memoria. Inténtalo de nuevo."
    );
  });

  it("disables every button while an analysis is running", () => {
    makeViewModel();
    expect(findAll(render(true), "review-memory-clear-button")[0].props.disabled).toBe(true);

    makeViewModel({ step: "confirming" });
    const view = render(true);
    expect(findAll(view, "review-memory-confirm-button")[0].props.disabled).toBe(true);
    expect(findAll(view, "review-memory-cancel-button")[0].props.disabled).toBe(true);
  });
});
