import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";

/** A suggestion the wiring passes through untouched; its content is irrelevant here. */
const SUGGESTION: Suggestion = {
  id: "s-1",
  context: "Contexto con texto original.",
  anchor: "texto original",
  suggestedText: "texto sugerido",
  justification: "Mas claro",
  category: "Claridad",
  severity: "medium",
  type: "track-change",
};

/** Doubles of the collaborators whose wiring the composition root is expected to get right. */
const doubles = vi.hoisted(() => ({
  navigateToText: vi.fn(),
  rejectSuggestion: vi.fn(),
  diagnosticsOptions: undefined as
    | { addinVersion: string; readHost: () => { platform: string; version: string } }
    | undefined,
}));

vi.mock("../../../adapters/word/WordAdapter", () => ({
  WordAdapter: class {
    navigateToText = doubles.navigateToText;
  },
}));
vi.mock("../../../adapters/hub/HubApplyFailureDiagnosticsAdapter", () => ({
  HubApplyFailureDiagnosticsAdapter: class {
    constructor(_client: unknown, options: typeof doubles.diagnosticsOptions) {
      doubles.diagnosticsOptions = options;
    }
  },
}));
vi.mock("../../../domain/review/ReviewLedgerRecordingResolver", () => ({
  ReviewLedgerRecordingResolver: class {
    rejectSuggestion = doubles.rejectSuggestion;
  },
}));

import { createTaskpaneComposition } from "../taskpane.helpers";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";

describe("createTaskpaneComposition", () => {
  beforeEach(() => {
    doubles.navigateToText.mockReset().mockResolvedValue({ status: "navigated" });
    doubles.rejectSuggestion.mockReset().mockResolvedValue({ status: "rejected" });
    doubles.diagnosticsOptions = undefined;
    (globalThis as { Office?: unknown }).Office = {
      context: { diagnostics: { platform: 3, version: "16.0.1" } },
    };
  });

  afterEach(() => {
    delete (globalThis as { Office?: unknown }).Office;
    delete (globalThis as { __ADDIN_VERSION__?: unknown }).__ADDIN_VERSION__;
  });

  it("reports the add-in version of the build and the Office host that diagnostics run on", () => {
    (globalThis as { __ADDIN_VERSION__?: string }).__ADDIN_VERSION__ = "1.3.1";

    createTaskpaneComposition();

    expect(doubles.diagnosticsOptions?.addinVersion).toBe("1.3.1");
    expect(doubles.diagnosticsOptions?.readHost()).toEqual({ platform: "3", version: "16.0.1" });
  });

  it("reports an unknown add-in version when the build did not inject one", () => {
    createTaskpaneComposition();

    expect(doubles.diagnosticsOptions?.addinVersion).toBe("unknown");
  });

  it("gives the cards a navigation that goes through the Word document port", async () => {
    const { bootstrapRuntime } = createTaskpaneComposition();
    const suggestion = SUGGESTION;

    await bootstrapRuntime.cardRendererDeps.navigateToText(suggestion);

    expect(doubles.navigateToText).toHaveBeenCalledWith(suggestion);
  });

  it("gives the cards a reject that goes through the recording resolver with the comment", async () => {
    const { bootstrapRuntime } = createTaskpaneComposition();
    const suggestion = SUGGESTION;

    await bootstrapRuntime.cardRendererDeps.rejectSuggestion(suggestion, "no me gusta");

    expect(doubles.rejectSuggestion).toHaveBeenCalledWith(suggestion, "no me gusta");
  });
});
