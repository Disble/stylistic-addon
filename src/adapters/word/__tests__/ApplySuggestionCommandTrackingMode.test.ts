import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import {
  createApplyEnvironment,
  makeSuggestion,
  rangeOf,
} from "./ApplySuggestionCommandTestHelper";
import type { ApplyEnvironment } from "./ApplySuggestionCommandTestHelper.types";

/** Gives the environment a document that records every read and write of its tracking mode. */
function watchTrackingMode(env: ApplyEnvironment, initialMode: string) {
  const assignments: string[] = [];
  let mode = initialMode;
  const document = {
    load: vi.fn(),
    get changeTrackingMode() {
      return mode;
    },
    set changeTrackingMode(next: string) {
      assignments.push(next);
      mode = next;
    },
  };
  Object.assign(env.context, { document });
  return { document, assignments };
}

describe("ApplySuggestionCommand.applyAt tracking-mode guards", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it.each([
    ["replace", makeSuggestion()],
    ["delete-only", makeSuggestion({ suggestedText: "" })],
    ["formatting", makeSuggestion({ suggestedText: "*texto original*" })],
    ["comment-only", makeSuggestion({ type: "comment-only", suggestedText: undefined })],
  ])("never loads or changes Track Changes for a %s suggestion", async (_name, suggestion) => {
    const env = createApplyEnvironment({ suggestion });
    const { document, assignments } = watchTrackingMode(env, "trackMine");

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(document.load).not.toHaveBeenCalled();
    expect(assignments).toEqual([]);
    expect(document.changeTrackingMode).toBe("trackMine");
  });
});
