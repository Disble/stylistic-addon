import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it, vi } from "vitest";

import { ReviewToast } from "../ReviewToast";

describe("ReviewToast", () => {
  it("shows the message and its action", () => {
    const markup = renderToStaticMarkup(
      React.createElement(ReviewToast, {
        actionLabel: "Deshacer",
        message: "2 sugerencias descartadas",
        onAction: vi.fn(),
      })
    );

    expect(markup).toContain('data-testid="review-toast"');
    expect(markup).toContain("2 sugerencias descartadas");
    expect(markup).toContain('data-testid="review-toast-action"');
    expect(markup).toContain("Deshacer");
  });

  it("is announced politely and takes no layout space", () => {
    const markup = renderToStaticMarkup(React.createElement(ReviewToast, { message: "Aviso" }));

    expect(markup).toContain('role="status"');
    expect(markup).toContain('aria-live="polite"');
  });

  it("shows a plain notice without a button when it has no action", () => {
    const markup = renderToStaticMarkup(
      React.createElement(ReviewToast, { message: "Empezó una revisión nueva." })
    );

    expect(markup).toContain("Empezó una revisión nueva.");
    expect(markup).not.toContain("review-toast-action");
    expect(markup).not.toContain("<button");
  });
});
