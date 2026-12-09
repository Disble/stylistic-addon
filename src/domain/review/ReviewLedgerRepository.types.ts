import type { ReviewLedger } from "./ReviewLedger";

/** Why the stored ledger cannot be used in this session. */
export type ReviewLedgerUnavailableReason =
  | "unsupported"
  | "unreadable"
  | "load-failed"
  | "reconcile-failed";

/** Outcome of restoring the ledger when the task pane opens. */
export type ReviewLedgerRestoreResult =
  | { status: "restored"; ledger: ReviewLedger }
  | { status: "unavailable"; reason: ReviewLedgerUnavailableReason };

/** The repository's view of the stored ledger once it has been read. */
export type ReviewLedgerRepositoryState =
  | { status: "ready"; ledger: ReviewLedger }
  | { status: "blocked"; reason: "unsupported" | "unreadable" | "load-failed" };
