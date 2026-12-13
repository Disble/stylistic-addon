import { describe, expect, it } from "vitest";
import { resolveHeroActions, toInstructionsExcerpt } from "../AnalysisProgressHero.helpers";

/** Builds an async session in the given phase. */
function session(
  phase: "idle" | "polling" | "retryable-failure",
  ids: { active?: string; retryable?: string } = {}
) {
  return {
    phase,
    isSelection: false,
    activeAnalysisId: ids.active ?? null,
    retryableAnalysisId: ids.retryable ?? null,
  };
}

describe("resolveHeroActions", () => {
  it("offers cancel only while polling a known run", () => {
    expect(resolveHeroActions(session("polling", { active: "run-1" }))).toEqual({
      canCancel: true,
      canRetryQuery: false,
    });
    expect(resolveHeroActions(session("polling")).canCancel).toBe(false);
    expect(resolveHeroActions(session("idle")).canCancel).toBe(false);
  });

  it("offers the query retry only after a retryable failure of a known run", () => {
    expect(resolveHeroActions(session("retryable-failure", { retryable: "run-1" }))).toEqual({
      canCancel: false,
      canRetryQuery: true,
    });
    expect(resolveHeroActions(session("retryable-failure")).canRetryQuery).toBe(false);
  });
});

describe("toInstructionsExcerpt", () => {
  it("collapses whitespace so the clamp counts words, not line breaks", () => {
    expect(toInstructionsExcerpt("  Respeta\n\nlos   regionalismos. ")).toBe(
      "Respeta los regionalismos."
    );
  });

  it("hides the excerpt when there are no instructions", () => {
    expect(toInstructionsExcerpt(null)).toBeNull();
    expect(toInstructionsExcerpt("  \n ")).toBeNull();
  });

  it("cuts a very long text so the pane never holds the whole of it", () => {
    const excerpt = toInstructionsExcerpt("palabra ".repeat(200));

    expect(excerpt?.length).toBeLessThanOrEqual(281);
    expect(excerpt?.endsWith("…")).toBe(true);
  });
});
