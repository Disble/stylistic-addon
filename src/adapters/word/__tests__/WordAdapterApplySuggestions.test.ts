import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { DocumentSnapshot } from "../../../domain/addressing/DocumentSnapshot.types";
import {
  createParagraphHost,
  makeSnapshotParagraph,
  makeTarget,
} from "../location/ParagraphTargetLocator/__tests__/ParagraphTargetLocatorTestHelper";
// The helper registers the command mock, so it is imported before the adapter.
import { getCommandMocks, installWordWithContext } from "./WordAdapterTestHelper";
import { WordAdapter } from "../WordAdapter";

/**
 * A Word context that holds the given paragraphs and, for the review state,
 * one pending Stylistic content control per tag.
 */
function createContext(texts: Record<string, string>, tags: string[], trackingMode: string) {
  const host = createParagraphHost(Object.entries(texts).map(([key, text]) => ({ key, text })));
  const snapshot: DocumentSnapshot = {
    paragraphs: Object.entries(texts).map(([key, text]) => makeSnapshotParagraph(key, text)),
  };
  const document = {
    ...host.document,
    contentControls: { load: vi.fn(), items: tags.map((tag) => ({ tag })) },
    load: vi.fn(),
    changeTrackingMode: trackingMode,
  };
  const context = { document, sync: host.sync };
  return {
    context,
    host,
    snapshot,
    paragraph: (key: string) => snapshot.paragraphs[Number(key.slice(1)) - 1],
  };
}

describe("WordAdapter.applySuggestions", () => {
  const commandMocks = getCommandMocks();
  let adapter: WordAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    vi.spyOn(console, "log").mockImplementation(() => undefined);
    vi.spyOn(console, "warn").mockImplementation(() => undefined);
    commandMocks.applyAt.mockImplementation(async (target) => ({
      success: true,
      commandId: target.suggestion.id,
    }));
    adapter = new WordAdapter();
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("returns the empty aggregate result when there are no suggestions", async () => {
    const { context, snapshot } = createContext({ p1: "uno" }, [], "off");
    installWordWithContext(context);

    await expect(adapter.applySuggestions([], snapshot)).resolves.toEqual({
      successCount: 0,
      failedSuggestions: [],
      pendingAfter: {
        pendingStylisticArtifacts: 0,
        hasPendingStylisticArtifacts: false,
        trackChangesActive: false,
      },
      documentState: "idle",
      trackChangesActivatedForBatch: false,
      pendingComments: [],
    });

    expect(commandMocks.constructor).not.toHaveBeenCalled();
  });

  it("does not enable Track Changes for comment-only batches", async () => {
    const { context, snapshot, paragraph } = createContext(
      { p1: "texto original" },
      ["stylistic:comment-only:s-1"],
      "off"
    );
    installWordWithContext(context);
    const target = makeTarget("s-1", paragraph("p1"), "texto", {
      suggestion: { type: "comment-only", suggestedText: undefined },
    });

    const result = await adapter.applySuggestions([target], snapshot);

    expect(result.successCount).toBe(1);
    expect(result.trackChangesActivatedForBatch).toBe(false);
    expect(context.document.changeTrackingMode).toBe("off");
  });

  it("enables Track Changes lazily for the first track-change batch", async () => {
    const { context, snapshot, paragraph } = createContext(
      { p1: "texto original" },
      ["stylistic:track-change:s-1"],
      "off"
    );
    installWordWithContext(context);

    const result = await adapter.applySuggestions(
      [makeTarget("s-1", paragraph("p1"), "texto")],
      snapshot
    );

    expect(result.trackChangesActivatedForBatch).toBe(true);
    expect(result.pendingAfter.trackChangesActive).toBe(true);
    expect(context.document.changeTrackingMode).toBe("trackAll");
  });

  it("binds each target in its paragraph and hands the command that range", async () => {
    const { context, host, snapshot, paragraph } = createContext(
      { p1: "Contexto uno", p2: "Contexto dos" },
      [],
      "trackAll"
    );
    installWordWithContext(context);
    const first = makeTarget("s-1", paragraph("p1"), "uno");
    const second = makeTarget("s-2", paragraph("p2"), "dos");

    await adapter.applySuggestions([first, second], snapshot);

    expect(commandMocks.applyAt).toHaveBeenCalledWith(first, host.hits("p1", "uno")[0]);
    expect(commandMocks.applyAt).toHaveBeenCalledWith(second, host.hits("p2", "dos")[0]);
  });

  it("exposes the orchestrator aggregate result and progress through the adapter facade", async () => {
    const { context, snapshot, paragraph } = createContext(
      { p1: "Contexto uno", p2: "Contexto dos" },
      ["stylistic:track-change:s-1"],
      "trackAll"
    );
    installWordWithContext(context);
    const first = makeTarget("s-1", paragraph("p1"), "uno");
    const second = makeTarget("s-2", paragraph("p2"), "dos");
    const pendingComment = { suggestionId: "s-1", tag: "stylistic:track-change:s-1", content: "c" };
    commandMocks.applyAt.mockImplementation(async (target) =>
      target.suggestion.id === "s-1"
        ? { success: true, commandId: "s-1", pendingComment }
        : {
            success: false,
            commandId: "s-2",
            error: "Anchor cubierto por un Content Control existente",
            failureReason: "covered-by-existing-cc",
          }
    );
    const onProgress = vi.fn();

    await expect(adapter.applySuggestions([first, second], snapshot, onProgress)).resolves.toEqual({
      successCount: 1,
      failedSuggestions: [
        {
          suggestion: second.suggestion,
          reason: "covered-by-existing-cc",
          message: "Anchor cubierto por un Content Control existente",
          appliedBefore: ["s-1"],
        },
      ],
      pendingAfter: {
        pendingStylisticArtifacts: 1,
        hasPendingStylisticArtifacts: true,
        trackChangesActive: true,
      },
      documentState: "pending-review",
      trackChangesActivatedForBatch: false,
      pendingComments: [pendingComment],
    });
    expect(onProgress).toHaveBeenCalledTimes(2);
    expect(onProgress).toHaveBeenLastCalledWith("applying", 2, 2, "Aplicando sugerencia 2 de 2...");
  });

  it("passes the marking callback through to the orchestrator", async () => {
    const { context, snapshot, paragraph } = createContext(
      { p1: "Contexto uno" },
      ["stylistic:track-change:s-1"],
      "trackAll"
    );
    installWordWithContext(context);
    const target = makeTarget("s-1", paragraph("p1"), "uno");
    const onMarking = vi.fn();

    await adapter.applySuggestions([target], snapshot, undefined, onMarking);

    expect(onMarking).toHaveBeenCalledExactlyOnceWith({
      suggestion: target.suggestion,
      position: 1,
      total: 1,
    });
  });
});
