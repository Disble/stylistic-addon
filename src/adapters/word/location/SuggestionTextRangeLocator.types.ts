import type { LocateFailureDiagnosis } from "../../../domain/DocumentApplication.types";

/** Options for diagnostic logging while locating textual suggestion ranges. */
export type SuggestionTextRangeLocatorOptions = {
  commandId?: string;
  logPrefix?: string;
  /**
   * The suggestion's context as Word exposes it after an earlier change of the
   * same batch. Searched only after the suggestion's own context misses.
   */
  rebasedContext?: string;
};

/** Located anchor range, or the diagnosis of why it could not be located. */
export type SuggestionTextLocation =
  | { range: Word.Range; failure?: undefined }
  | { range: null; failure: LocateFailureDiagnosis };
