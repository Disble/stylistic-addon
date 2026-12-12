import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { WordAdapter } from "../WordAdapter";
import { installWordWithContext } from "./WordAdapterTestHelper";

/** Valid v4 UUID persisted as the document identity in the fake Office settings. */
const PERSISTED_UUID = "123e4567-e89b-42d3-a456-426614174000";

/** Installs a fake Office settings bag that already holds `value` for every key. */
function installOfficeSettings(value: unknown): void {
  (globalThis as unknown as { Office: unknown }).Office = {
    context: { document: { settings: { get: vi.fn(() => value), set: vi.fn() } } },
  };
}

describe("WordAdapter delegation", () => {
  let adapter: WordAdapter;

  beforeEach(() => {
    adapter = new WordAdapter();
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    delete (globalThis as unknown as { Office?: unknown }).Office;
  });

  it("returns the persisted document UUID", async () => {
    installOfficeSettings(PERSISTED_UUID);

    await expect(adapter.getDocumentUuid()).resolves.toBe(PERSISTED_UUID);
  });

  it("derives the document review state from the document content controls", async () => {
    installWordWithContext({
      document: {
        contentControls: { items: [{ tag: "stylistic:track-change:s1" }], load: vi.fn() },
        load: vi.fn(),
        changeTrackingMode: "trackAll",
      },
      sync: vi.fn().mockResolvedValue(undefined),
    });

    await expect(adapter.getDocumentReviewState()).resolves.toEqual({
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    });
  });

  it("turns Track Changes off in the document", async () => {
    const context = {
      document: { changeTrackingMode: "trackAll" },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    installWordWithContext(context);

    await adapter.disableTrackChanges();

    expect(context.document.changeTrackingMode).toBe("off");
    expect(context.sync).toHaveBeenCalledOnce();
  });

  it("forwards selection changes to the listener until it unsubscribes", async () => {
    let selectionText = "uno";
    installWordWithContext({
      document: { getSelection: () => ({ text: selectionText, load: vi.fn() }) },
      sync: vi.fn().mockResolvedValue(undefined),
    });
    (globalThis as unknown as { Office: unknown }).Office = {
      EventType: { DocumentSelectionChanged: "documentSelectionChanged" },
      AsyncResultStatus: { Succeeded: "succeeded" },
      context: {
        document: {
          addHandlerAsync: vi.fn((_type: string, _handler: unknown, done: (r: unknown) => void) =>
            done({ status: "succeeded" })
          ),
        },
      },
    };
    const listener = vi.fn();

    const unsubscribe = adapter.subscribeSelectionChanges(listener);
    await vi.waitFor(() => expect(listener).toHaveBeenCalledOnce());

    expect(listener).toHaveBeenCalledWith({ hasSelection: true, charCount: 3, preview: "uno" });
    unsubscribe();
    selectionText = "dos";
  });
});
