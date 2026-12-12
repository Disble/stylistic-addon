import type { SuggestionApplicationFailure } from "../DocumentApplication.types";
import type { Suggestion } from "../suggestion/Suggestion.types";

/** One paragraph as it read when the analysis text was taken. */
export interface SnapshotParagraph {
  /** Host key of the paragraph, valid for the session that read it. */
  key: string;

  /** The paragraph's text with its pending tracked changes read as accepted. */
  text: string;

  /** Whether the analysis text marks this paragraph's indentation with a tab. */
  indented: boolean;

  /**
   * Whether the paragraph had pending tracked changes when it was read. Its
   * `text` is then the reviewed reading, and it is compared and searched the
   * same way when its suggestions are applied.
   */
  pendingChanges: boolean;
}

/** The paragraphs an analysis covers, in document order. Never persisted. */
export interface DocumentSnapshot {
  paragraphs: SnapshotParagraph[];
}

/** Where one paragraph's own text sits inside the analysis text. */
export interface AnalysisTextParagraph {
  key: string;
  /** Offset of the paragraph's first own character in the analysis text. */
  start: number;
  /** Offset just past its last own character. */
  end: number;
}

/** The text sent to analysis and the place of every paragraph in it. */
export interface AnalysisText {
  text: string;
  paragraphs: AnalysisTextParagraph[];
}

/** An exact place in the snapshot: a span of one paragraph's text. */
export interface SuggestionAddress {
  paragraphKey: string;
  offset: number;
  length: number;
}

/** A suggestion together with the one place it applies to. */
export interface AddressedSuggestion {
  suggestion: Suggestion;
  address: SuggestionAddress;
  /** The snapshot text at the address: what the document holds there. */
  targetText: string;
}

/** Outcome of addressing a batch: the placed suggestions and the refused ones. */
export interface AddressingResult {
  addressed: AddressedSuggestion[];
  failures: SuggestionApplicationFailure[];
}
