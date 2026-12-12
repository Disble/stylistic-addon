import { describe, expect, it } from "vitest";
import { AMBIGUOUS_MESSAGE } from "../../../../../domain/addressing/addressSuggestions";
import {
  PARAGRAPH_CHANGED_MESSAGE,
  UNSEARCHABLE_TARGET_MESSAGE,
} from "../ParagraphTargetLocator.constants";
import { ParagraphTargetLocator } from "../ParagraphTargetLocator";
import {
  createParagraphHost,
  makeSnapshotParagraph,
  makeTarget,
} from "./ParagraphTargetLocatorTestHelper";

/** Search options the locator is expected to pass to Word. */
const SEARCH_OPTIONS = { matchCase: true, matchWholeWord: false };

describe("ParagraphTargetLocator.bind", () => {
  const locator = new ParagraphTargetLocator();

  it("binds every target of a paragraph to the hit at its place, in the order received", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato y el perro");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
    const dog = makeTarget("dog", paragraph, "perro");
    const cat = makeTarget("cat", paragraph, "gato");

    const bound = await locator.bind(host.context, paragraph, [dog, cat]);

    expect(bound).toEqual([
      { target: dog, range: host.hits("p1", "perro")[0] },
      { target: cat, range: host.hits("p1", "gato")[0] },
    ]);
    expect(bound[0].range).toBe(host.hits("p1", "perro")[0]);
    expect(host.document.getParagraphByUniqueLocalId).toHaveBeenCalledWith("p1");
    expect(host.paragraph("p1").search).toHaveBeenCalledWith("perro", SEARCH_OPTIONS);
    expect(host.paragraph("p1").search).toHaveBeenCalledWith("gato", SEARCH_OPTIONS);
  });

  it("reads a paragraph without pending changes through its text, never through its reviewed reading", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);

    await locator.bind(host.context, paragraph, [makeTarget("cat", paragraph, "gato")]);

    expect(host.paragraph("p1").getReviewedText).not.toHaveBeenCalled();
    expect(host.hits("p1", "gato")[0].getReviewedText).not.toHaveBeenCalled();
  });

  it("fails every target with paragraph-changed when no paragraph has the key, and searches nothing", async () => {
    const paragraph = makeSnapshotParagraph("gone", "El gato y el perro");
    const host = createParagraphHost([{ key: "other", text: "Otro párrafo" }]);
    const targets = [makeTarget("cat", paragraph, "gato"), makeTarget("dog", paragraph, "perro")];

    const bound = await locator.bind(host.context, paragraph, targets);

    const failure = { reason: "paragraph-changed", message: PARAGRAPH_CHANGED_MESSAGE };
    expect(bound).toEqual([
      { target: targets[0], failure },
      { target: targets[1], failure },
    ]);
    expect(host.paragraph("other").search).not.toHaveBeenCalled();
  });

  it("fails every target with paragraph-changed when the paragraph no longer reads as the snapshot", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato y el perro");
    const host = createParagraphHost([{ key: "p1", text: "El gato y el loro" }]);
    const targets = [makeTarget("cat", paragraph, "gato"), makeTarget("dog", paragraph, "perro")];

    const bound = await locator.bind(host.context, paragraph, targets);

    const failure = { reason: "paragraph-changed", message: PARAGRAPH_CHANGED_MESSAGE };
    expect(bound).toEqual([
      { target: targets[0], failure },
      { target: targets[1], failure },
    ]);
    expect(host.paragraph("p1").search).not.toHaveBeenCalled();
  });

  it("lets a Word error that is not a missing paragraph reach the caller", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
    host.sync.mockRejectedValueOnce(new Error("GeneralException"));

    await expect(
      locator.bind(host.context, paragraph, [makeTarget("cat", paragraph, "gato")])
    ).rejects.toThrow("GeneralException");
  });

  it("lets a Word error that is not an unsearchable target reach the caller from the search", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
    host.sync.mockResolvedValueOnce(undefined).mockRejectedValueOnce(new Error("GeneralException"));

    await expect(
      locator.bind(host.context, paragraph, [makeTarget("cat", paragraph, "gato")])
    ).rejects.toThrow("GeneralException");
  });

  it("binds a repeated text to the occurrence its address names", async () => {
    const paragraph = makeSnapshotParagraph("p1", "uno dos uno tres uno");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
    const targets = [0, 1, 2].map((nth) => makeTarget(`s${nth}`, paragraph, "uno", { nth }));

    const bound = await locator.bind(host.context, paragraph, targets);

    const hits = host.hits("p1", "uno");
    expect(hits).toHaveLength(3);
    expect(bound.map(({ range }) => range)).toEqual(hits);
    bound.forEach(({ range }, index) => expect(range).toBe(hits[index]));
  });

  it("fails with ambiguous when Word finds more hits than the snapshot has occurrences", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato y el perro");
    const host = createParagraphHost([
      { key: "p1", text: paragraph.text, searchHits: { gato: [3, 13] } },
    ]);
    const target = makeTarget("cat", paragraph, "gato");

    const bound = await locator.bind(host.context, paragraph, [target]);

    expect(bound).toEqual([
      { target, failure: { reason: "ambiguous", message: AMBIGUOUS_MESSAGE } },
    ]);
  });

  it("fails with ambiguous when Word finds fewer hits than the snapshot has occurrences", async () => {
    const paragraph = makeSnapshotParagraph("p1", "uno dos uno");
    const host = createParagraphHost([
      { key: "p1", text: paragraph.text, searchHits: { uno: [0] } },
    ]);
    const target = makeTarget("s1", paragraph, "uno", { nth: 1 });

    const bound = await locator.bind(host.context, paragraph, [target]);

    expect(bound).toEqual([
      { target, failure: { reason: "ambiguous", message: AMBIGUOUS_MESSAGE } },
    ]);
  });

  it("fails with ambiguous when the address is not one of the snapshot's occurrences", async () => {
    const paragraph = makeSnapshotParagraph("p1", "aaaa");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
    const target = {
      ...makeTarget("s1", paragraph, "aa"),
      address: { paragraphKey: "p1", offset: 1, length: 2 },
    };

    const bound = await locator.bind(host.context, paragraph, [target]);

    expect(bound).toEqual([
      { target, failure: { reason: "ambiguous", message: AMBIGUOUS_MESSAGE } },
    ]);
    expect(host.paragraph("p1").search).not.toHaveBeenCalled();
  });

  it("fails with command-error only for the target Word cannot search", async () => {
    const paragraph = makeSnapshotParagraph("p1", "El gato y el perro");
    const host = createParagraphHost([{ key: "p1", text: paragraph.text, unsearchable: ["gato"] }]);
    const cat = makeTarget("cat", paragraph, "gato");
    const dog = makeTarget("dog", paragraph, "perro");

    const bound = await locator.bind(host.context, paragraph, [cat, dog]);

    expect(bound).toEqual([
      { target: cat, failure: { reason: "command-error", message: UNSEARCHABLE_TARGET_MESSAGE } },
      { target: dog, range: host.hits("p1", "perro")[0] },
    ]);
  });

  describe("a target longer than Word's 255-character search", () => {
    // Numbered words, so neither the head nor the tail occurs twice.
    const longText = Array.from({ length: 80 }, (_, index) => `palabra${index}`).join(" ");
    const paragraph = makeSnapshotParagraph("p1", `Inicio ${longText} fin`);

    it("is bound as its head joined to its tail, which must read as the whole target", async () => {
      const host = createParagraphHost([{ key: "p1", text: paragraph.text }]);
      const target = makeTarget("long", paragraph, longText);

      const bound = await locator.bind(host.context, paragraph, [target]);

      expect(longText.length).toBeGreaterThan(255);
      const head = host.hits("p1", longText.slice(0, 200))[0];
      const tail = host.hits("p1", longText.slice(-200))[0];
      expect(host.paragraph("p1").search).not.toHaveBeenCalledWith(longText, SEARCH_OPTIONS);
      expect(head.expandTo).toHaveBeenCalledWith(tail);
      expect(bound).toHaveLength(1);
      expect(bound[0].failure).toBeUndefined();
      expect(bound[0].range).toMatchObject({ text: longText });
    });

    it("fails with ambiguous when the joined span does not read as the target", async () => {
      const host = createParagraphHost([
        { key: "p1", text: paragraph.text, expandedReading: `${longText}!` },
      ]);
      const target = makeTarget("long", paragraph, longText);

      const bound = await locator.bind(host.context, paragraph, [target]);

      expect(bound).toEqual([
        { target, failure: { reason: "ambiguous", message: AMBIGUOUS_MESSAGE } },
      ]);
    });
  });

  describe("a paragraph with pending tracked changes", () => {
    // "uno" appears twice in the raw text but the first one is deleted text.
    const raw = "uno uno dos";
    const reviewed = "uno dos";
    const paragraph = makeSnapshotParagraph("p1", reviewed, { pendingChanges: true });

    it("compares the reviewed reading, whose paragraph mark is dropped, with the snapshot", async () => {
      const host = createParagraphHost([
        { key: "p1", text: raw, reviewedText: reviewed, deletedAt: [0] },
      ]);
      const target = makeTarget("dos", paragraph, "dos");

      const bound = await locator.bind(host.context, paragraph, [target]);

      expect(host.paragraph("p1").getReviewedText).toHaveBeenCalledWith("Current");
      expect(bound).toEqual([{ target, range: host.hits("p1", "dos")[0] }]);
    });

    it("ignores a hit that reads empty because it sits in deleted text", async () => {
      const host = createParagraphHost([
        { key: "p1", text: raw, reviewedText: reviewed, deletedAt: [0] },
      ]);
      const target = makeTarget("uno", paragraph, "uno");

      const bound = await locator.bind(host.context, paragraph, [target]);

      const [deleted, live] = host.hits("p1", "uno");
      expect(deleted.getReviewedText).toHaveBeenCalledWith("Current");
      expect(bound).toHaveLength(1);
      expect(bound[0].range).toBe(live);
    });

    it("counts the deleted hit when the paragraph is not flagged as having pending changes", async () => {
      const unflagged = makeSnapshotParagraph("p1", raw);
      const host = createParagraphHost([{ key: "p1", text: raw, deletedAt: [0] }]);
      const target = makeTarget("uno", unflagged, "uno");

      const bound = await locator.bind(host.context, unflagged, [target]);

      expect(bound[0].range).toBe(host.hits("p1", "uno")[0]);
    });

    it("fails with paragraph-changed when its reviewed reading no longer matches", async () => {
      const host = createParagraphHost([
        { key: "p1", text: raw, reviewedText: "uno dos tres", deletedAt: [0] },
      ]);
      const target = makeTarget("dos", paragraph, "dos");

      const bound = await locator.bind(host.context, paragraph, [target]);

      expect(bound).toEqual([
        { target, failure: { reason: "paragraph-changed", message: PARAGRAPH_CHANGED_MESSAGE } },
      ]);
    });
  });
});
