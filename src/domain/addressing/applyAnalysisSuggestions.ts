import type { ApplySuggestionsResult } from "../DocumentApplication.types";
import type { ProgressCallback, SuggestionMarkingCallback } from "../pipeline/PipelineEvents";
import type { IDocumentPort } from "../ports";
import type { Suggestion } from "../suggestion/Suggestion.types";
import { addressSuggestions } from "./addressSuggestions";
import type { DocumentSnapshot } from "./DocumentSnapshot.types";

/**
 * The one way suggestions of an analysis reach the document: each is addressed
 * against the snapshot the analysis text came from, the addressed ones are
 * applied, and the result reports the refused ones next to those the document
 * failed to take.
 */
export async function applyAnalysisSuggestions(
  documentPort: Pick<IDocumentPort, "applySuggestions">,
  snapshot: DocumentSnapshot,
  suggestions: Suggestion[],
  onProgress?: ProgressCallback,
  onMarking?: SuggestionMarkingCallback
): Promise<ApplySuggestionsResult> {
  const { addressed, failures } = addressSuggestions(snapshot, suggestions);
  const result = await documentPort.applySuggestions(addressed, snapshot, onProgress, onMarking);
  return { ...result, failedSuggestions: [...failures, ...result.failedSuggestions] };
}
