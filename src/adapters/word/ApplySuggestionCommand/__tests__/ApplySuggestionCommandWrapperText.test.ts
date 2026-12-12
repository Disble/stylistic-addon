import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import { WRAPPER_TEXT_MISMATCH_MESSAGE } from "../ApplySuggestionCommand.constants";
import {
  createApplyEnvironment,
  makeSuggestion,
  operationalWrapperTag,
  operationalWrapperTitle,
  rangeOf,
} from "./ApplySuggestionCommandTestHelper";

/** Wrapper result whose text does not match the suggestion, used to trigger the mismatch failure. */
const MISMATCH = {
  success: false,
  commandId: "s1",
  error: WRAPPER_TEXT_MISMATCH_MESSAGE,
};

describe("ApplySuggestionCommand.applyAt wrapper text", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("deletes the wrapper it created and changes nothing when the wrapper does not hold the whole target", async () => {
    const env = createApplyEnvironment({
      targetText: "texto original  ",
      wrapperText: "texto original",
    });

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result).toEqual(MISMATCH);
    expect(env.createdWrapper.load).toHaveBeenCalledWith("text");
    expect(env.createdWrapper.delete).toHaveBeenCalledWith(true);
    expect(env.range.insertText).not.toHaveBeenCalled();
    expect(env.annotation.tag).toBe("");
  });

  it("keeps a wrapper it reused, and changes nothing, when it does not hold the whole target", async () => {
    const suggestion = makeSuggestion();
    const env = createApplyEnvironment({
      suggestion,
      parent: {
        tag: operationalWrapperTag(suggestion),
        title: operationalWrapperTitle(suggestion),
        text: "texto",
      },
    });

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result).toEqual(MISMATCH);
    expect(env.range.parentContentControlOrNullObject.delete).not.toHaveBeenCalled();
    expect(env.createdWrapper.delete).not.toHaveBeenCalled();
    expect(env.range.insertText).not.toHaveBeenCalled();
  });

  it("accepts a wrapper that holds exactly the target text", async () => {
    const env = createApplyEnvironment({
      targetText: "texto original  ",
      wrapperText: "texto original  ",
    });

    const result = await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

    expect(result).toMatchObject({ success: true, commandId: "s1" });
    expect(env.createdWrapper.delete).not.toHaveBeenCalled();
  });
});
