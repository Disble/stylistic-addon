import type { DocumentReviewState } from "../../../../domain/review/DocumentReviewStateMachine";
import type {
  ReplaceSuggestionIdentity,
  SuggestionObservationStatus,
} from "../../../../domain/suggestion/Suggestion.types";
import type {
  CleanupPreview,
  ResolutionExecutionReport,
  SuggestionActionResult,
} from "../../../../domain/suggestion/SuggestionResolutionWorkflow";

/** Shared action label used by resolve-suggestion workflows. */
export type ResolveSuggestionAction = "accept" | "reject";

/** Internal workflow outcome that keeps before/after review snapshots together. */
export type ResolveSuggestionOutcome = {
  status: SuggestionActionResult["status"];
  trackedChangesAffected: number;
  commentDeleted: boolean;
  pendingBefore: DocumentReviewState;
  pendingAfter: DocumentReviewState;
  executionReport?: ResolutionExecutionReport;
  error?: string;
  cleanupPreview?: CleanupPreview;
};

/** Terminal success states produced by resolution workflows. */
export type ResolutionStatus =
  | "accepted"
  | "rejected"
  | "unobservable"
  | "identity-lost"
  | "ambiguous-location"
  | "mixed-group";

/** Stylistic comment plus its actionable range. */
export type ColocatedCommentContext = {
  comment: Word.Comment;
  range: Word.Range;
};

/** Replace-specific evidence gathered while observing a suggestion. */
export type ReplaceObservationContext = {
  identity?: ReplaceSuggestionIdentity;
  trackedChanges: Word.TrackedChange[];
  trackedChangesCollection?: ResolutionTrackedChangeCollection;
  observationStatus: SuggestionObservationStatus;
  debugMetadata?: ResolutionObservationDebugMetadata;
  group?: OperationalWrapperGroup;
};

/** Executable tracked-change collection owned by one operational scope. */
export type ResolutionTrackedChangeCollection = {
  items: Word.TrackedChange[];
  load: (options?: unknown) => void;
  acceptAll: () => void;
  rejectAll: () => void;
};

/** One wrapper selected as part of an explicit operational replace group. */
type OperationalWrapperGroupMember = {
  cc: Word.ContentControl;
  identity: ReplaceSuggestionIdentity;
};

/** Explicit contiguous replace group resolved from operational wrapper metadata. */
export type OperationalWrapperGroup = {
  groupId: string;
  members: OperationalWrapperGroupMember[];
  status: "single" | "contiguous" | "mixed" | "ambiguous";
};

/** Which wrapper, title and comment the observation selected. */
type ResolutionSelectionMetadata = {
  selectedCcTag?: string;
  selectedCcTitleKind?: string;
  selectedCommentFound?: boolean;
  observationStatus?: SuggestionObservationStatus;
  identityVersion?: string;
};

/** How many tracked changes each observed scope held. */
type ResolutionTrackedChangeCounts = {
  ccTrackedChangesCount?: number;
  ccRangeTrackedChangesCount?: number;
  operationalAnchorTrackedChangesCount?: number;
  commentTrackedChangesCount?: number;
};

/** Operational anchor and wrapper-group facts of the observation. */
type ResolutionWrapperMetadata = {
  operationalAnchorFound?: boolean;
  wrapperGroupId?: string;
  wrapperGroupSize?: number;
  wrapperGroupStatus?: string;
};

/** Primitive debug metadata captured during observation for telemetry/logging. */
export type ResolutionObservationDebugMetadata = ResolutionSelectionMetadata &
  ResolutionTrackedChangeCounts &
  ResolutionWrapperMetadata;

/** Normalized resolution observation returned to the command orchestrator. */
export type ResolutionObservation = Omit<ReplaceObservationContext, "identity"> & {
  selectedCc: Word.ContentControl;
  selectedComment: ColocatedCommentContext | null;
};

/** Result of locating candidate artifacts for one suggestion. */
export type LocatedSuggestionArtifacts = {
  candidates: Word.ContentControl[];
  selectedCc: Word.ContentControl | null;
  locateStatus: SuggestionObservationStatus | "cc-not-found";
};

/** Input for comment-only resolution after the anchor CC is known. */
export type CommentOnlyResolutionRequest = {
  context: Word.RequestContext;
  cc: Word.ContentControl;
  colocatedComment: ColocatedCommentContext | null;
  pendingBefore: DocumentReviewState;
};
