import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it, vi } from "vitest";

import { SettingsToolbar } from "../SettingsToolbar";

/** Renders the toolbar to static markup with optional extra props. */
function render(extra: Record<string, unknown> = {}): string {
  return renderToStaticMarkup(
    React.createElement(SettingsToolbar, { onOpenSettings: vi.fn(), ...extra })
  );
}

describe("SettingsToolbar", () => {
  it("shows only the settings gear while the review is not finished", () => {
    const markup = render({ isReviewFinished: false, onCloseReview: vi.fn() });

    expect(markup).toContain('data-testid="open-settings-button"');
    expect(markup).not.toContain("Revisión terminada");
    expect(markup).not.toContain('data-testid="close-review-button"');
  });

  it("shows the finished notice and a primary Cerrar revisión button beside the gear", () => {
    const markup = render({ isReviewFinished: true, onCloseReview: vi.fn() });

    expect(markup).toContain("Revisión terminada");
    expect(markup).toContain('data-testid="close-review-button"');
    expect(markup).toContain("Cerrar revisión");
    expect(markup).toContain("fui-Button");
    expect(markup).toContain('data-testid="open-settings-button"');
    expect(markup.indexOf("Revisión terminada")).toBeLessThan(
      markup.indexOf('data-testid="open-settings-button"')
    );
  });
});
