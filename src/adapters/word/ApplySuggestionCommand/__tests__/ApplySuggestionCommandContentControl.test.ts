import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { ApplySuggestionCommand } from "../ApplySuggestionCommand";
import {
  COVERED_BY_CONTENT_CONTROL_MESSAGE,
  INSERTED_TEXT_NOT_ISOLATED_MESSAGE,
} from "../ApplySuggestionCommand.constants";
import {
  createApplyEnvironment,
  makeSuggestion,
  operationalWrapperTag,
  operationalWrapperTitle,
  rangeOf,
} from "./ApplySuggestionCommandTestHelper";

/** Title prefix that marks a content control as carrying a Stylistic identity payload. */
const IDENTITY_TITLE_PREFIX = "stylistic-meta-v2:";
/** Comment body used by the fake Stylistic comments in these tests. */
const COMMENT_CONTENT = "[Estilo]\nMejora la claridad";

describe("ApplySuggestionCommand.applyAt", () => {
  beforeEach(() => {
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  describe("replace", () => {
    it("wraps the target, replaces its text and annotates the inserted side, leaving the comment pending", async () => {
      const suggestion = makeSuggestion({ id: "replace-1", suggestedText: "texto sugerido" });
      const env = createApplyEnvironment({ suggestion });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: true,
        commandId: "replace-1",
        pendingComment: {
          suggestionId: "replace-1",
          tag: "stylistic:track-change:replace-1",
          content: COMMENT_CONTENT,
        },
      });
      expect(env.range.insertContentControl).toHaveBeenCalledOnce();
      expect(env.createdWrapper.tag).toBe("stylistic-operational-wrapper:replace-1");
      expect(env.createdWrapper.appearance).toBe("Hidden");
      expect(env.createdWrapper.cannotDelete).toBe(false);
      expect(env.range.insertText).toHaveBeenCalledWith("texto sugerido", "Replace");
      expect(env.inserted.insertContentControl).toHaveBeenCalledOnce();
      expect(env.annotation).toEqual({
        tag: "stylistic:track-change:replace-1",
        title: "texto original",
        appearance: "Hidden",
        cannotDelete: false,
      });
      expect(env.createdWrapper.delete).not.toHaveBeenCalled();
    });

    it("persists the replace identity on the operational wrapper", async () => {
      const suggestion = makeSuggestion({
        id: "replace-1",
        context: "Contexto con texto original.",
      });
      const env = createApplyEnvironment({ suggestion });

      await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

      expect(env.createdWrapper.title.startsWith(IDENTITY_TITLE_PREFIX)).toBe(true);
      expect(JSON.parse(env.createdWrapper.title.slice(IDENTITY_TITLE_PREFIX.length))).toEqual({
        suggestionId: "replace-1",
        version: "operational-wrapper-v1",
        insertedSideRef: {
          kind: "content-control",
          role: "inserted-side",
          value: "stylistic:track-change:replace-1",
        },
        deletedSideRef: { kind: "anchor", role: "deleted-side", value: "texto original" },
        anchorRef: {
          kind: "anchor",
          role: "operational-anchor",
          value: "Contexto con texto original.",
        },
        groupId: "replace-1",
        groupIndex: 0,
        groupSize: 1,
      });
    });

    it("changes nothing more and fails when the range Word returns still holds the original side", async () => {
      const env = createApplyEnvironment({
        insertedReading: { current: "texto sugerido", original: "texto original" },
      });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: false,
        commandId: "s1",
        error: INSERTED_TEXT_NOT_ISOLATED_MESSAGE,
      });
      expect(env.inserted.insertContentControl).not.toHaveBeenCalled();
      expect(env.annotation.tag).toBe("");
    });

    it("lets the error of a Word call reach the caller without touching Track Changes", async () => {
      const env = createApplyEnvironment({ insertError: new Error("insert failed") });
      const document = { changeTrackingMode: "trackAll", load: vi.fn() };
      Object.assign(env.context, { document });

      await expect(
        new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env))
      ).rejects.toThrow("insert failed");

      expect(document.changeTrackingMode).toBe("trackAll");
      expect(document.load).not.toHaveBeenCalled();
    });
  });

  describe("delete-only", () => {
    it("deletes the target and annotates the wrapper instead of an inserted side", async () => {
      const suggestion = makeSuggestion({ id: "delete-only-1", suggestedText: "" });
      const env = createApplyEnvironment({ suggestion });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: true,
        commandId: "delete-only-1",
        pendingComment: {
          suggestionId: "delete-only-1",
          tag: "stylistic:track-change:delete-only-1",
          content: COMMENT_CONTENT,
        },
      });
      expect(env.range.insertText).toHaveBeenCalledWith("", "Replace");
      expect(env.wrapperRange.insertContentControl).toHaveBeenCalledOnce();
      expect(env.inserted.insertContentControl).not.toHaveBeenCalled();
      expect(env.annotation.tag).toBe("stylistic:track-change:delete-only-1");
    });
  });

  describe("formatting", () => {
    it("applies markdown typography as native formatting without inserting literal asterisks", async () => {
      const suggestion = makeSuggestion({
        id: "format-italic-1",
        suggestedText: "*texto original*",
      });
      const env = createApplyEnvironment({ suggestion });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: true,
        commandId: "format-italic-1",
        pendingComment: {
          suggestionId: "format-italic-1",
          tag: "stylistic:track-change:format-italic-1",
          content: COMMENT_CONTENT,
        },
      });
      expect(env.range.font).toEqual({ italic: true, bold: false });
      expect(env.range.insertText).not.toHaveBeenCalled();
      expect(env.range.insertContentControl).toHaveBeenCalledTimes(2);
      expect(env.annotation.tag).toBe("stylistic:track-change:format-italic-1");
    });

    it("applies bold from double asterisks", async () => {
      const suggestion = makeSuggestion({ suggestedText: "**texto original**" });
      const env = createApplyEnvironment({ suggestion });

      await new ApplySuggestionCommand(env.target).applyAt(env.context, rangeOf(env));

      expect(env.range.font).toEqual({ italic: false, bold: true });
      expect(env.range.insertText).not.toHaveBeenCalled();
    });
  });

  describe("operational wrapper", () => {
    it("reuses the wrapper that already surrounds the target instead of creating another", async () => {
      const suggestion = makeSuggestion({ id: "replace-existing" });
      const env = createApplyEnvironment({
        suggestion,
        parent: {
          tag: operationalWrapperTag(suggestion),
          title: operationalWrapperTitle(suggestion),
        },
      });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toMatchObject({ success: true, commandId: "replace-existing" });
      expect(env.range.insertContentControl).not.toHaveBeenCalled();
      expect(env.range.insertText).toHaveBeenCalledWith("texto sugerido", "Replace");
    });

    it("fails before any change when a Stylistic control that is not an operational wrapper covers the target", async () => {
      const env = createApplyEnvironment({ parent: { tag: "stylistic:track-change:existing" } });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: false,
        commandId: "s1",
        error: COVERED_BY_CONTENT_CONTROL_MESSAGE,
        failureReason: "covered-by-existing-cc",
      });
      expect(env.range.insertText).not.toHaveBeenCalled();
      expect(env.range.insertContentControl).not.toHaveBeenCalled();
    });

    it("fails before any change when the surrounding wrapper belongs to another suggestion", async () => {
      const other = makeSuggestion({ id: "replace-dup" });
      const env = createApplyEnvironment({
        parent: { tag: operationalWrapperTag(other), title: operationalWrapperTitle(other) },
      });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: false,
        commandId: "s1",
        error: COVERED_BY_CONTENT_CONTROL_MESSAGE,
        failureReason: "covered-by-existing-cc",
      });
      expect(env.range.insertText).not.toHaveBeenCalled();
    });

    it("wraps a target that sits inside a control that is not Stylistic's", async () => {
      const env = createApplyEnvironment({ parent: { tag: "user-template-field" } });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toMatchObject({ success: true, commandId: "s1" });
      expect(env.range.insertContentControl).toHaveBeenCalledTimes(1);
    });
  });

  describe("comment-only", () => {
    const commentOnly = makeSuggestion({
      id: "comment-1",
      type: "comment-only",
      suggestedText: undefined,
    });

    it("annotates the target with no wrapper and no change, leaving the comment pending", async () => {
      const env = createApplyEnvironment({ suggestion: commentOnly });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: true,
        commandId: "comment-1",
        pendingComment: {
          suggestionId: "comment-1",
          tag: "stylistic:comment-only:comment-1",
          content: COMMENT_CONTENT,
        },
      });
      expect(env.range.insertContentControl).toHaveBeenCalledOnce();
      expect(env.range.insertText).not.toHaveBeenCalled();
      expect(env.annotation).toEqual({
        tag: "stylistic:comment-only:comment-1",
        title: "texto original",
        appearance: "Hidden",
        cannotDelete: false,
      });
    });

    it("annotates a target inside a template control whose tag is null", async () => {
      const env = createApplyEnvironment({ suggestion: commentOnly, parent: { tag: null } });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toMatchObject({ success: true, commandId: "comment-1" });
      expect(env.annotation.tag).toBe("stylistic:comment-only:comment-1");
    });

    it("fails with covered-by-existing-cc, and keeps the covering control, when a Stylistic control covers the target", async () => {
      const env = createApplyEnvironment({
        suggestion: commentOnly,
        parent: { tag: "stylistic:track-change:s9" },
      });

      const result = await new ApplySuggestionCommand(env.target).applyAt(
        env.context,
        rangeOf(env)
      );

      expect(result).toEqual({
        success: false,
        commandId: "comment-1",
        error: COVERED_BY_CONTENT_CONTROL_MESSAGE,
        failureReason: "covered-by-existing-cc",
      });
      expect(env.range.insertContentControl).not.toHaveBeenCalled();
      expect(env.range.parentContentControlOrNullObject.delete).not.toHaveBeenCalled();
    });
  });
});
