import type { Mock } from "vitest";

/** One paragraph of the fake document, as Word would expose it. */
export type FakeParagraphSpec = {
  key: string;

  /** The paragraph's raw `text`, deleted text included. */
  text: string;

  /** The "Current" reviewed reading, when it differs from `text`. */
  reviewedText?: string;

  /** Offsets in `text` of the hits that sit inside deleted text. */
  deletedAt?: number[];

  /** Search texts Word rejects with `SearchStringInvalidOrTooLong`. */
  unsearchable?: string[];

  /** Where Word finds a search text, when that is not where the text occurs. */
  searchHits?: Record<string, number[]>;

  /** What the span of a head and tail hit reads as, when it is not their text. */
  expandedReading?: string;
};

/** One hit of a paragraph search, or the span that joins two of them. */
export type FakeHit = {
  text: string;
  start: number;
  load: Mock;
  getReviewedText: Mock;
  expandTo: Mock;
};

/** The fake document plus handles to inspect what the binder asked of it. */
export type FakeParagraphHost = {
  context: Word.RequestContext;
  document: { getParagraphByUniqueLocalId: Mock };
  sync: Mock;

  /** The fake paragraph with `key`. */
  paragraph: (key: string) => {
    text: string;
    getReviewedText: Mock;
    search: Mock;
  };

  /** The hits a search for `text` returns in the paragraph with `key`. */
  hits: (key: string, text: string) => FakeHit[];
};
