import type { Mock } from "vitest";
import type { AddressedSuggestion } from "../../../../../domain/addressing/DocumentSnapshot.types";
import type { Suggestion } from "../../../../../domain/suggestion/Suggestion.types";

/** A content control Word hands back: the properties the command sets on it. */
export type MockControl = {
  tag: string;
  title: string;
  appearance: string;
  cannotDelete: boolean;
};

/** A range of the fake document, with the calls the command makes on it. */
export type MockRange = {
  text: string;
  font: { italic: boolean; bold: boolean };
  load: Mock;
  insertText: Mock;
  insertContentControl: Mock;
  getReviewedText: Mock;
  parentContentControlOrNullObject: MockParentControl;
};

/** The control around the target before the command runs: none, or an existing one. */
export type MockParentControl = {
  isNullObject: boolean;
  tag: string | null;
  title?: string;
  text?: string;
  load: Mock;
  delete: Mock;
  getRange?: Mock;
};

/** The operational wrapper the command creates around the target. */
export type MockWrapper = MockControl & {
  text: string;
  load: Mock;
  delete: Mock;
  getRange: Mock;
};

/** The fake document and handles to everything the command may touch. */
export type ApplyEnvironment = {
  context: Word.RequestContext;
  sync: Mock;
  target: AddressedSuggestion;

  /** The range `applyAt` is given: exactly the target. */
  range: MockRange;

  /** The range `insertText` returns: the inserted side of a replace. */
  inserted: MockRange;

  /** The range of the wrapper, where a delete-only is annotated. */
  wrapperRange: MockRange;

  /** The wrapper Word creates when the target has no operational wrapper. */
  createdWrapper: MockWrapper;

  /** The control the annotation is written on. */
  annotation: MockControl;
};

/** What a test may vary about the document around the target. */
export type ApplyEnvironmentOptions = {
  suggestion?: Suggestion;

  /** The text of the target range; defaults to the suggestion's anchor. */
  targetText?: string;

  /** An existing control around the target. */
  parent?: { tag: string | null; title?: string; text?: string };

  /** What the wrapper Word creates holds; defaults to the target text. */
  wrapperText?: string;

  /** How the range `insertText` returns reads in the current and original reading. */
  insertedReading?: { current: string; original: string };

  /** Fails `insertText` with this error. */
  insertError?: Error;
};
