import * as React from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { AnalysisHeroShell } from "../AnalysisHeroShell";
import type { AnalysisHeroShellProps } from "../AnalysisHeroShell.types";

/** Renders the shell to static markup with the given props over a minimal base. */
function render(overrides: Partial<AnalysisHeroShellProps> = {}): string {
  return renderToStaticMarkup(
    React.createElement(AnalysisHeroShell, {
      sectionLabelledById: "hero-title",
      testId: "hero-shell",
      title: "Titulo",
      message: "Mensaje",
      illustration: React.createElement("svg", { "data-testid": "hero-illustration" }),
      ...overrides,
    })
  );
}

describe("AnalysisHeroShell", () => {
  it("labels the section by its title and renders title, message and illustration", () => {
    const markup = render();

    expect(markup).toContain('aria-labelledby="hero-title"');
    expect(markup).toContain('data-testid="hero-shell"');
    expect(markup).toContain('id="hero-title"');
    expect(markup).toContain("Titulo");
    expect(markup).toContain("Mensaje");
    expect(markup).toContain('data-testid="hero-illustration"');
  });

  it("omits the retry-kind marker and the actions area when none are given", () => {
    const markup = render();

    expect(markup).not.toContain("data-retry-kind");
    expect(markup).not.toContain('data-testid="hero-action"');
  });

  it("renders the retry-kind marker, the supplement and the actions when given", () => {
    const markup = render({
      dataRetryKind: "retry-query",
      messageSupplement: React.createElement("em", null, "Suplemento"),
      actions: React.createElement("button", { "data-testid": "hero-action" }, "Hacer"),
    });

    expect(markup).toContain('data-retry-kind="retry-query"');
    expect(markup).toContain("<em>Suplemento</em>");
    expect(markup).toContain('data-testid="hero-action"');
  });
});
