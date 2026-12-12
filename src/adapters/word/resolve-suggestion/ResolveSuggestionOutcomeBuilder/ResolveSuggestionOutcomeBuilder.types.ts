import type { DocumentReviewState } from "../../../../domain/review/DocumentReviewStateMachine";
import type { LocatedSuggestionArtifacts } from "../ResolutionContext";

/** Artifacts located for a suggestion together with the review state read right after. */
export type LocatedWithReviewState = LocatedSuggestionArtifacts & {
  pendingBefore: DocumentReviewState;
};
