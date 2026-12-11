import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { WordAdapter } from "../WordAdapter";
import {
  createFakeDocument,
  installOfficeDocumentSettings,
  installRejectingWord,
  installWordWithContext,
} from "./WordAdapterTestHelper";

describe("WordAdapter.getTextToAnalyze", () => {
  const documentUuid = "11111111-1111-4111-8111-111111111111";
  let adapter: WordAdapter;

  beforeEach(() => {
    vi.clearAllMocks();
    installOfficeDocumentSettings({ existingValue: documentUuid });
    adapter = new WordAdapter();
    vi.spyOn(console, "log").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("returns the analysis text, its scope, the document identity and the snapshot it came from", async () => {
    const fake = createFakeDocument({
      selection: { text: "  ", paragraphs: [] },
      body: [
        { key: "b1", text: "Título", styleBuiltIn: "Title" },
        { key: "b2", text: "Cuerpo con sangría.", firstLineIndent: 18 },
      ],
    });
    const run = installWordWithContext(fake.context);

    await expect(adapter.getTextToAnalyze()).resolves.toEqual({
      text: "Título\n\n\tCuerpo con sangría.",
      isSelection: false,
      documentUuid,
      snapshot: {
        paragraphs: [
          { key: "b1", text: "Título", indented: false, pendingChanges: false },
          { key: "b2", text: "Cuerpo con sangría.", indented: true, pendingChanges: false },
        ],
      },
    });
    expect(run).toHaveBeenCalledOnce();
  });

  it("propagates Word.run errors", async () => {
    installRejectingWord(new Error("Office host unavailable"));

    await expect(adapter.getTextToAnalyze()).rejects.toThrow("Office host unavailable");
  });
});
