import type { ResolutionPhase } from "../suggestion/SuggestionResolutionWorkflow.types";

/** Version of the persisted ledger format. Readers never overwrite a ledger with another version. */
export const REVIEW_LEDGER_SCHEMA_VERSION = 1;

/** Resolution phases that fail before Word is mutated: the suggestion is still pending. */
export const PRE_MUTATION_RESOLUTION_PHASES: readonly ResolutionPhase[] = [
  "locate",
  "observe-before",
];
