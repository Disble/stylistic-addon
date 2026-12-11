/** Diagnostic payload for one apply-suggestion range candidate. */
export interface ApplySuggestionRangeCandidateDiagnostics {
  /** Plain `Range.text` exposed by Word for the inspected candidate. */
  text: string;

  /** Current reviewed text exposed by Word. */
  current: string;

  /** Original reviewed text exposed by Word. */
  original: string;

  /** Whether the candidate satisfies the current-side-only predicate. */
  passes: boolean;
}
