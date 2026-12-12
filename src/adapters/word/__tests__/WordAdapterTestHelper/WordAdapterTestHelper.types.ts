/** Callback shape accepted by the fake `Word.run` harness. */
export type WordRunCallback<T> = (context: any) => Promise<T> | T;

/** One paragraph of the fake document the text source reads. */
export type FakeDocumentParagraph = {
  key: string;
  text: string;
  styleBuiltIn?: string;
  firstLineIndent?: number;
  leftIndent?: number;

  /**
   * What `getReviewedText("Current")` returns, paragraph mark included. Giving
   * it also gives the paragraph a pending tracked change.
   */
  reviewedReading?: string;
};

/** The paragraphs of the fake document: the selection's (when it holds any) and the body's. */
export type FakeDocumentOptions = {
  selection?: { text: string; paragraphs: FakeDocumentParagraph[] };
  body: FakeDocumentParagraph[];
};
