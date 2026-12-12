import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { SuggestionResolutionCleanup } from "../SuggestionResolutionCleanup";

/** Builds a content control whose delete behavior is injected. */
function makeContentControl(tag: string, deleteImpl: () => void = () => undefined) {
  return { tag, delete: vi.fn(deleteImpl) };
}

/** Builds a request context over the given content controls and tracking mode. */
function makeContext(
  contentControls: Array<ReturnType<typeof makeContentControl>>,
  changeTrackingMode: string
) {
  const modesAtSync: string[] = [];
  const context = {
    document: {
      changeTrackingMode,
      contentControls: { items: contentControls, load: vi.fn() },
      load: vi.fn(),
    },
    sync: vi.fn(async () => {
      modesAtSync.push(context.document.changeTrackingMode);
    }),
  };
  return {
    context: context as unknown as Word.RequestContext,
    document: context.document,
    modesAtSync,
  };
}

describe("SuggestionResolutionCleanup.deleteResolvedTrackChangeMetadata", () => {
  beforeEach(() => {
    (globalThis as unknown as { Word: unknown }).Word = {
      ChangeTrackingMode: { off: "off", trackAll: "trackAll", trackMine: "trackMine" },
    };
  });

  afterEach(() => {
    delete (globalThis as unknown as { Word?: unknown }).Word;
  });

  it("reports a content control whose deletion fails and keeps deleting the others", async () => {
    const cleanup = new SuggestionResolutionCleanup("s-1", "accept");
    const failing = makeContentControl("stylistic-operational-wrapper:s-1", () => {
      throw new Error("host refused delete");
    });
    const healthy = makeContentControl("stylistic:track-change:s-1");
    const { context } = makeContext([failing, healthy], "trackAll");

    const result = await cleanup.deleteResolvedTrackChangeMetadata(context);

    expect(result.failedContentControls).toEqual([
      { tag: "stylistic-operational-wrapper:s-1", error: "host refused delete" },
    ]);
    expect(result.deletedContentControls).toEqual(["stylistic:track-change:s-1"]);
    expect(healthy.delete).toHaveBeenCalledWith(true);
  });

  it("does not touch the tracking mode when Track Changes is already off", async () => {
    const cleanup = new SuggestionResolutionCleanup("s-1", "reject");
    const wrapper = makeContentControl("stylistic-operational-wrapper:s-1");
    const { context, document, modesAtSync } = makeContext([wrapper], "off");

    const result = await cleanup.deleteResolvedTrackChangeMetadata(context);

    expect(result.deletedContentControls).toEqual(["stylistic-operational-wrapper:s-1"]);
    expect(document.changeTrackingMode).toBe("off");
    expect(modesAtSync.every((mode) => mode === "off")).toBe(true);
  });
});
