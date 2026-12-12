import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { TrackChangeSubtypeResolver } from "../../apply-suggestion/TrackChangeSubtypeResolver";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import { INSERTED_TEXT_NOT_ISOLATED_MESSAGE } from "../ApplySuggestionCommand.constants";
import {
  createApplyEnvironment,
  makeSuggestion,
  rangeOf,
} from "./ApplySuggestionCommandTestHelper";

describe("ApplySuggestionCommand.applyAt degraded suggestions", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("deletes the target when the suggestion carries no suggested text at all", async () => {
    const suggestion = makeSuggestion({ id: "no-text" });
    delete (suggestion as { suggestedText?: string }).suggestedText;
    const env = createApplyEnvironment({ suggestion });

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result.success).toBe(true);
    expect(env.range.insertText).toHaveBeenCalledWith("", "Replace");
  });

  it("fails without touching the text when a formatting subtype carries no instruction", async () => {
    vi.spyOn(TrackChangeSubtypeResolver.prototype, "resolve").mockReturnValue({
      subtype: "formatting",
    });
    const env = createApplyEnvironment();

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result).toEqual({
      success: false,
      commandId: "s1",
      error: INSERTED_TEXT_NOT_ISOLATED_MESSAGE,
    });
    expect(env.range.insertText).not.toHaveBeenCalled();
    expect(env.range.font).toEqual({ italic: false, bold: false });
  });
});
