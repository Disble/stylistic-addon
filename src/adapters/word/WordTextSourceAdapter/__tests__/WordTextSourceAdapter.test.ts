import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { PARAGRAPH_LOAD_FIELDS } from "../WordTextSourceAdapter.constants";
import { WordTextSourceAdapter } from "../WordTextSourceAdapter";
import {
  createFakeDocument,
  installRejectingWord,
  installWordWithContext,
} from "../../__tests__/WordAdapterTestHelper";

/** Document identifier the fake identity port returns. */
const documentUuid = "11111111-1111-4111-8111-111111111111";

describe("WordTextSourceAdapter.getTextToAnalyze", () => {
  let adapter: WordTextSourceAdapter;

  beforeEach(() => {
    adapter = new WordTextSourceAdapter({
      getDocumentUuid: vi.fn().mockResolvedValue(documentUuid),
      getDocumentTitle: vi.fn().mockReturnValue("Chapter 3"),
    } as never);
    vi.spyOn(console, "log").mockImplementation(() => undefined);
  });

  afterEach(() => {
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  describe("scope", () => {
    it("reads the paragraphs of the selection when it holds text, and never loads the body's", async () => {
      const fake = createFakeDocument({
        selection: {
          text: "Texto seleccionado",
          paragraphs: [{ key: "s1", text: "Texto seleccionado" }],
        },
        body: [
          { key: "b1", text: "Texto del documento" },
          { key: "b2", text: "Otro párrafo" },
        ],
      });
      installWordWithContext(fake.context);

      const source = await adapter.getTextToAnalyze();

      expect(source).toEqual({
        text: "Texto seleccionado",
        isSelection: true,
        documentUuid,
        documentTitle: "Chapter 3",
        snapshot: {
          paragraphs: [
            { key: "s1", text: "Texto seleccionado", indented: false, pendingChanges: false },
          ],
        },
      });
      expect(fake.selection.load).toHaveBeenCalledWith("text");
      expect(fake.selection.paragraphs.load).toHaveBeenCalledWith(PARAGRAPH_LOAD_FIELDS);
      expect(fake.body.paragraphs.load).not.toHaveBeenCalled();
    });

    it.each([
      ["empty", ""],
      ["only whitespace", "   \n  "],
    ])("reads the body's paragraphs when the selection is %s", async (_name, selectionText) => {
      const fake = createFakeDocument({
        selection: { text: selectionText, paragraphs: [{ key: "s1", text: "Párrafo del cursor" }] },
        body: [
          { key: "b1", text: "Primer párrafo" },
          { key: "b2", text: "Segundo párrafo" },
        ],
      });
      installWordWithContext(fake.context);

      const source = await adapter.getTextToAnalyze();

      expect(source.isSelection).toBe(false);
      expect(source.text).toBe("Primer párrafo\n\nSegundo párrafo");
      expect(source.snapshot.paragraphs.map(({ key }) => key)).toEqual(["b1", "b2"]);
      expect(fake.body.paragraphs.load).toHaveBeenCalledWith(PARAGRAPH_LOAD_FIELDS);
      expect(fake.selection.paragraphs.load).not.toHaveBeenCalled();
    });

    it("returns the document identity next to the text", async () => {
      installWordWithContext(createFakeDocument({ body: [{ key: "b1", text: "Texto" }] }).context);

      await expect(adapter.getTextToAnalyze()).resolves.toMatchObject({
        documentUuid,
        documentTitle: "Chapter 3",
      });
    });

    it("takes a body that holds one empty paragraph as an empty text with that one paragraph", async () => {
      installWordWithContext(createFakeDocument({ body: [{ key: "b1", text: "" }] }).context);

      const source = await adapter.getTextToAnalyze();

      expect(source.text).toBe("");
      expect(source.snapshot.paragraphs).toEqual([
        { key: "b1", text: "", indented: false, pendingChanges: false },
      ]);
    });
  });

  describe("snapshot", () => {
    it("records for each paragraph its key, its text and whether its indentation is marked", async () => {
      const fake = createFakeDocument({
        body: [
          { key: "title", text: "Capítulo 1", styleBuiltIn: "Title", leftIndent: 36 },
          { key: "plain", text: "Primer párrafo." },
          { key: "first-line", text: "Segundo párrafo.", firstLineIndent: 18 },
          { key: "left", text: "Tercer párrafo.", leftIndent: 18 },
        ],
      });
      installWordWithContext(fake.context);

      const { snapshot } = await adapter.getTextToAnalyze();

      expect(snapshot.paragraphs).toEqual([
        { key: "title", text: "Capítulo 1", indented: false, pendingChanges: false },
        { key: "plain", text: "Primer párrafo.", indented: false, pendingChanges: false },
        { key: "first-line", text: "Segundo párrafo.", indented: true, pendingChanges: false },
        { key: "left", text: "Tercer párrafo.", indented: true, pendingChanges: false },
      ]);
    });

    it("reads a paragraph without pending changes through its text, never through its reviewed reading", async () => {
      const fake = createFakeDocument({
        body: [
          { key: "b1", text: "Sin cambios" },
          { key: "b2", text: "Con cambios", reviewedReading: "Con cambios pendientes\r" },
        ],
      });
      installWordWithContext(fake.context);

      await adapter.getTextToAnalyze();

      const [unchanged, changed] = fake.body.paragraphs.items;
      expect(unchanged.getReviewedText).not.toHaveBeenCalled();
      expect(changed.getReviewedText).toHaveBeenCalledWith("Current");
    });

    it("reads a paragraph with pending changes as they would read accepted, without its paragraph mark", async () => {
      const fake = createFakeDocument({
        body: [
          { key: "b1", text: "El gato negro" },
          { key: "b2", text: "El perro viejo y feo", reviewedReading: "El perro feo\r" },
        ],
      });
      installWordWithContext(fake.context);

      const { snapshot, text } = await adapter.getTextToAnalyze();

      expect(snapshot.paragraphs).toEqual([
        { key: "b1", text: "El gato negro", indented: false, pendingChanges: false },
        { key: "b2", text: "El perro feo", indented: false, pendingChanges: true },
      ]);
      expect(text).toBe("El gato negro\n\nEl perro feo");
    });

    it("looks for pending changes over the whole of the first to the whole of the last paragraph in scope", async () => {
      const fake = createFakeDocument({
        selection: {
          text: "algo",
          paragraphs: [
            { key: "s1", text: "Uno" },
            { key: "s2", text: "Dos" },
            { key: "s3", text: "Tres" },
          ],
        },
        body: [{ key: "b1", text: "Cuerpo" }],
      });
      installWordWithContext(fake.context);

      await adapter.getTextToAnalyze();

      const [first, , last] = fake.selection.paragraphs.items;
      expect(first.getRange).toHaveBeenCalledWith("Whole");
      expect(last.getRange).toHaveBeenCalledWith("Whole");
      expect(first.whole.expandTo).toHaveBeenCalledWith(last.whole);
      expect(fake.selection.paragraphs.expanded.getTrackedChanges).toHaveBeenCalledOnce();
    });
  });

  describe("analysis text", () => {
    it("marks an indented paragraph with a tab and joins the paragraphs with a blank line", async () => {
      const fake = createFakeDocument({
        body: [
          { key: "b1", text: "Primer párrafo." },
          { key: "b2", text: "Segundo párrafo con sangría.", firstLineIndent: 18 },
        ],
      });
      installWordWithContext(fake.context);

      const { text } = await adapter.getTextToAnalyze();

      expect(text).toBe("Primer párrafo.\n\n\tSegundo párrafo con sangría.");
    });

    it("keeps a heading apart from the body paragraphs without marking it as indented", async () => {
      const fake = createFakeDocument({
        body: [
          { key: "b1", text: "Capítulo 1", styleBuiltIn: "Title", firstLineIndent: 18 },
          { key: "b2", text: "Primer párrafo del capítulo." },
        ],
      });
      installWordWithContext(fake.context);

      const { text } = await adapter.getTextToAnalyze();

      expect(text).toBe("Capítulo 1\n\nPrimer párrafo del capítulo.");
    });

    it("does not add a second tab to an indented paragraph that already starts with one", async () => {
      const fake = createFakeDocument({
        body: [{ key: "b1", text: "\tYa con tabulador.", firstLineIndent: 18 }],
      });
      installWordWithContext(fake.context);

      const { text } = await adapter.getTextToAnalyze();

      expect(text).toBe("\tYa con tabulador.");
    });
  });

  it("propagates Word.run errors", async () => {
    const run = installRejectingWord(new Error("Office host unavailable"));

    await expect(adapter.getTextToAnalyze()).rejects.toThrow("Office host unavailable");

    expect(run).toHaveBeenCalledOnce();
  });
});
