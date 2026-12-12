import { vi } from "vitest";
import type {
  AddressedSuggestion,
  SnapshotParagraph,
} from "../../../../../../domain/addressing/DocumentSnapshot.types";
import type { Suggestion } from "../../../../../../domain/suggestion/Suggestion.types";
import type {
  FakeHit,
  FakeParagraphHost,
  FakeParagraphSpec,
} from "./ParagraphTargetLocatorTestHelper.types";

/** Longest piece Word's search accepts is 255; this is how it reports a longer one. */
const SEARCH_TOO_LONG_ERROR = "SearchStringInvalidOrTooLong";

/**
 * Builds a strict stand-in for the part of Word the binder talks to: a
 * document that hands out paragraphs by key, paragraph search that finds hits
 * in the raw text (deleted text included), and a `sync` that fails the way
 * Word does for a missing paragraph or a search it rejects.
 */
export function createParagraphHost(specs: FakeParagraphSpec[]): FakeParagraphHost {
  const specsByKey = new Map(specs.map((spec) => [spec.key, spec]));
  const hitsByKeyAndText = new Map<string, FakeHit[]>();
  let pendingError: Error | undefined;

  const hitsOf = (key: string, text: string): FakeHit[] => {
    const cacheKey = `${key}\u0000${text}`;
    const cached = hitsByKeyAndText.get(cacheKey);
    if (cached) {
      return cached;
    }
    const spec = specsByKey.get(key);
    if (!spec) {
      throw new Error(`No paragraph "${key}" in the fake host`);
    }
    const starts = spec.searchHits?.[text] ?? findNonOverlappingStarts(spec.text, text);
    const hits = starts.map((start) => createHit(spec, text, start));
    hitsByKeyAndText.set(cacheKey, hits);
    return hits;
  };

  const createParagraph = (spec: FakeParagraphSpec) => ({
    text: spec.text,
    load: vi.fn(),
    getReviewedText: vi.fn(() => ({ value: `${spec.reviewedText ?? spec.text}\r` })),
    search: vi.fn((text: string) => {
      const items = spec.unsearchable?.includes(text) ? [] : hitsOf(spec.key, text);
      return {
        items,
        load: vi.fn(() => {
          if (spec.unsearchable?.includes(text)) {
            pendingError = new Error(SEARCH_TOO_LONG_ERROR);
          }
        }),
      };
    }),
  });

  const missingParagraph = () => ({
    load: vi.fn(() => {
      pendingError = new Error("ItemNotFound");
    }),
    getReviewedText: vi.fn(() => ({ value: "" })),
    search: vi.fn(),
  });

  const paragraphs = new Map(specs.map((spec) => [spec.key, createParagraph(spec)]));
  const document = {
    getParagraphByUniqueLocalId: vi.fn((key: string) => paragraphs.get(key) ?? missingParagraph()),
  };
  const sync = vi.fn(async () => {
    if (pendingError) {
      const error = pendingError;
      pendingError = undefined;
      throw error;
    }
  });

  return {
    context: { document, sync } as unknown as Word.RequestContext,
    document,
    sync,
    paragraph: (key) => {
      const paragraph = paragraphs.get(key);
      if (!paragraph) {
        throw new Error(`No paragraph "${key}" in the fake host`);
      }
      return paragraph;
    },
    hits: hitsOf,
  };
}

/**
 * Creates the hit a Word search returns for `text` found at `start` of the raw
 * text. Its `text` is the raw text; its reviewed reading is empty when the hit
 * sits inside deleted text.
 */
function createHit(spec: FakeParagraphSpec, text: string, start: number): FakeHit {
  const reading = spec.deletedAt?.includes(start) ? "" : text;
  const hit: FakeHit = {
    text,
    start,
    load: vi.fn(),
    getReviewedText: vi.fn(() => ({ value: reading })),
    expandTo: vi.fn((other: FakeHit) => {
      const spanText =
        spec.expandedReading ?? spec.text.slice(start, other.start + other.text.length);
      return {
        text: spanText,
        start,
        load: vi.fn(),
        getReviewedText: vi.fn(() => ({ value: spanText })),
      };
    }),
  };
  return hit;
}

/** Offsets of the left-to-right, non-overlapping occurrences of `piece` in `text`. */
function findNonOverlappingStarts(text: string, piece: string): number[] {
  const starts: number[] = [];
  let start = text.indexOf(piece);
  while (start >= 0) {
    starts.push(start);
    start = text.indexOf(piece, start + piece.length);
  }
  return starts;
}

/** The snapshot's reading of a paragraph, with the pending-changes flag off unless said. */
export function makeSnapshotParagraph(
  key: string,
  text: string,
  overrides: Partial<SnapshotParagraph> = {}
): SnapshotParagraph {
  return { key, text, indented: false, pendingChanges: false, ...overrides };
}

/**
 * An addressed suggestion for the `nth` occurrence (0-based) of `targetText`
 * in `paragraph`, placed the way the addressing function places it.
 */
export function makeTarget(
  id: string,
  paragraph: SnapshotParagraph,
  targetText: string,
  options: { nth?: number; suggestion?: Partial<Suggestion> } = {}
): AddressedSuggestion {
  const offset = nthIndexOf(paragraph.text, targetText, options.nth ?? 0);
  return {
    suggestion: {
      id,
      context: paragraph.text,
      anchor: targetText,
      suggestedText: `replacement-${id}`,
      justification: "justification",
      category: "category",
      severity: "medium",
      type: "track-change",
      ...options.suggestion,
    },
    address: { paragraphKey: paragraph.key, offset, length: targetText.length },
    targetText,
  };
}

/** Index of the `nth` (0-based) occurrence of `piece` in `text`; fails when it is not there. */
function nthIndexOf(text: string, piece: string, nth: number): number {
  let index = -1;
  for (let count = 0; count <= nth; count += 1) {
    index = text.indexOf(piece, index < 0 ? 0 : index + piece.length);
    if (index < 0) {
      throw new Error(`Occurrence ${nth} of "${piece}" is not in "${text}"`);
    }
  }
  return index;
}
