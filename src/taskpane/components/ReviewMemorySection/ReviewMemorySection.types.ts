/** Where the clearing flow currently is. */
export type ReviewMemoryStep = "idle" | "checking" | "confirming" | "clearing";

/** Result of the last clearing attempt, shown inline. */
export type ReviewMemoryOutcome = "none" | "success" | "failure";

/** Local state of the clearing flow. */
export type ReviewMemorySectionState = Readonly<{
  step: ReviewMemoryStep;
  hasPending: boolean;
  outcome: ReviewMemoryOutcome;
}>;

/** Events that move the clearing flow. */
export type ReviewMemorySectionAction =
  | Readonly<{ type: "check-started" }>
  | Readonly<{ type: "confirmation-requested"; hasPending: boolean }>
  | Readonly<{ type: "cancelled" }>
  | Readonly<{ type: "clear-started" }>
  | Readonly<{ type: "clear-finished"; cleared: boolean }>;

/** Dispatches an event into the clearing flow. */
export type ReviewMemoryDispatch = (action: ReviewMemorySectionAction) => void;

/** Props required to render the review-memory section. */
export type ReviewMemorySectionProps = Readonly<{
  isDisabled: boolean;
  /** Whether any recorded suggestion still waits for the author. */
  onHasPending: () => Promise<boolean>;
  /** Removes the review memory; resolves true when it was removed. */
  onClear: () => Promise<boolean>;
}>;

/** Actions the clearing flow needs from the composition layer. */
export type ReviewMemoryFlowDeps = Pick<ReviewMemorySectionProps, "onHasPending" | "onClear">;

/** Griffel class slots consumed by the review-memory section. */
export type ReviewMemorySectionClasses = Readonly<{
  root: string;
  title: string;
  description: string;
  button: string;
  confirmation: string;
  warning: string;
  actions: string;
  message: string;
}>;

/** View model consumed by the review-memory section component. */
export type ReviewMemorySectionViewModel = Readonly<{
  classes: ReviewMemorySectionClasses;
  state: ReviewMemorySectionState;
  onRequestClear: () => void;
  onConfirm: () => void;
  onCancel: () => void;
}>;
