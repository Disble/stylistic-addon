import { describe, expect, it } from "vitest";

import { buildAnalysisText } from "../buildAnalysisText";
import type { DocumentSnapshot } from "../DocumentSnapshot.types";

/** Document snapshot fixture the suggestions are addressed against. */
const snapshot: DocumentSnapshot = {
  paragraphs: [
    { key: "a", text: "Plain", indented: false, pendingChanges: false },
    { key: "b", text: "Indented", indented: true, pendingChanges: false },
    { key: "c", text: "\tAlready tabbed", indented: true, pendingChanges: false },
    { key: "d", text: "", indented: true, pendingChanges: false },
    { key: "e", text: "Last", indented: false, pendingChanges: false },
  ],
};

describe("buildAnalysisText", () => {
  it("joins the paragraphs with a blank line and marks the indentation of a paragraph that has text with one leading tab", () => {
    expect(buildAnalysisText(snapshot).text).toBe(
      "Plain\n\n\tIndented\n\n\tAlready tabbed\n\n\n\nLast"
    );
  });

  it("places every paragraph's own text after any added tab", () => {
    const { text, paragraphs } = buildAnalysisText(snapshot);

    expect(paragraphs.map((paragraph) => paragraph.key)).toEqual(["a", "b", "c", "d", "e"]);
    expect(paragraphs.map((paragraph) => text.slice(paragraph.start, paragraph.end))).toEqual([
      "Plain",
      "Indented",
      "\tAlready tabbed",
      "",
      "Last",
    ]);
  });

  it("is empty for a snapshot without paragraphs", () => {
    expect(buildAnalysisText({ paragraphs: [] })).toEqual({ text: "", paragraphs: [] });
  });
});
