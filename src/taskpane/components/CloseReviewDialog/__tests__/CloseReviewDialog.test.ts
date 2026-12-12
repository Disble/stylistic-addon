import * as React from "react";
import { describe, expect, it, vi } from "vitest";

import { CloseReviewDialog } from "../CloseReviewDialog";

/** React element carrying optional children and arbitrary props, as the tree walker sees it. */
type Node = React.ReactElement<{ children?: React.ReactNode; [key: string]: unknown }>;

/** Walks an element tree without rendering it (the dialog surface lives in a portal). */
function walk(node: React.ReactNode, visit: (element: Node) => void): void {
  React.Children.forEach(node, (child) => {
    if (React.isValidElement(child)) {
      const element = child as Node;
      visit(element);
      walk(element.props.children, visit);
    }
  });
}

/** Collects every text fragment found under an element tree. */
function texts(root: React.ReactNode): string[] {
  const found: string[] = [];
  const collect = (node: React.ReactNode): void =>
    React.Children.forEach(node, (child) => {
      if (typeof child === "string") found.push(child);
      else if (React.isValidElement(child)) collect((child as Node).props.children);
    });
  collect(root);
  return found;
}

/** Collects every button element found under an element tree. */
function buttons(root: React.ReactNode): Node[] {
  const found: Node[] = [];
  walk(root, (element) => {
    if ("appearance" in element.props) found.push(element);
  });
  return found;
}

/** Returns the visible label of a button element. */
function labelOf(button: Node): string {
  return texts(button.props.children).join("");
}

describe("CloseReviewDialog", () => {
  it("is a modal dialog opened by a primary Cerrar revisión button", () => {
    const dialog = CloseReviewDialog({ onConfirm: vi.fn() }) as Node;

    expect(dialog.props.modalType).toBe("modal");
    const [trigger] = buttons(dialog);
    expect(labelOf(trigger)).toBe("Cerrar revisión");
    expect(trigger.props.appearance).toBe("primary");
    expect(trigger.props["data-testid"]).toBe("close-review-button");
  });

  it("explains what is and is not erased, in the specified words", () => {
    const dialog = CloseReviewDialog({ onConfirm: vi.fn() });

    expect(texts(dialog)).toEqual(
      expect.arrayContaining([
        "¿Cerrar la revisión?",
        "Se borra el historial de tarjetas de este documento y el panel vuelve a empezar.",
        "Tu texto, los cambios marcados y los comentarios de Word no se tocan.",
      ])
    );
  });

  it("offers Cancelar, which does nothing, and a confirming Cerrar revisión", () => {
    const onConfirm = vi.fn();
    const dialog = CloseReviewDialog({ onConfirm });
    const [, cancel, confirm] = buttons(dialog);

    expect(labelOf(cancel)).toBe("Cancelar");
    expect(cancel.props.onClick).toBeUndefined();
    expect(labelOf(confirm)).toBe("Cerrar revisión");
    expect(confirm.props.appearance).toBe("primary");

    expect(onConfirm).not.toHaveBeenCalled();
    (confirm.props.onClick as () => void)();
    expect(onConfirm).toHaveBeenCalledOnce();
  });
});
