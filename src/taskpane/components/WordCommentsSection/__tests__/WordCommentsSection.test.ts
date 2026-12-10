import * as React from "react";
import { describe, expect, it, vi } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { WordCommentsSection } from "../WordCommentsSection";

describe("WordCommentsSection", () => {
  it("shows the switch with its label and a one-line hint", () => {
    const markup = renderToStaticMarkup(
      React.createElement(WordCommentsSection, {
        checked: true,
        isDisabled: false,
        onChange: vi.fn(),
      })
    );

    expect(markup).toContain('data-testid="word-comments-switch"');
    expect(markup).toContain("Insertar comentarios en Word");
    expect(markup).toContain("Si lo desactivas, las sugerencias no añaden comentarios en Word.");
  });
});
