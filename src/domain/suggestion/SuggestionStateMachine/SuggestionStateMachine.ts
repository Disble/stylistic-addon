/**
 * Suggestion Card State Machine — enforces valid state transitions for the
 * accept/reject lifecycle of a single suggestion card in the taskpane.
 *
 * Follows the `PipelineStateMachine` pattern exactly: explicit transition table,
 * throws on invalid transitions, logs every valid transition.
 *
 * States:
 * - `pending`          → Card awaiting user action. Buttons enabled.
 * - `resolving`        → Async Word API call in-flight. Buttons disabled.
 * - `accepted`         → User accepted from taskpane. Terminal.
 * - `rejected`         → User rejected from taskpane. Terminal.
 * - `unobservable`     → Word did not expose enough evidence to confirm resolution. Non-terminal.
 * - `identity-lost`    → Word exposed corrupt/incomplete operational-wrapper metadata. Terminal warning.
 * - `error`            → Word API threw. Non-terminal — user may retry.
 *
 * @module SuggestionStateMachine
 */

import type { SuggestionState } from "../Suggestion.types";
import type { SuggestionActionResult } from "../SuggestionResolutionWorkflow";
import {
  InvalidTransitionError,
  TransitionStateMachine,
} from "../../stateMachine/TransitionStateMachine";
import { SUGGESTION_STATE_TRANSITIONS } from "./SuggestionStateMachine.constants";

/** Raised when a suggestion card attempts an invalid state transition. */
export class InvalidSuggestionTransitionError extends InvalidTransitionError {
  constructor(from: SuggestionState, to: SuggestionState, allowed: readonly SuggestionState[]) {
    super("SuggestionStateMachine", from, to, allowed);
    this.name = "InvalidSuggestionTransitionError";
  }
}

/** Enforces valid taskpane state transitions for one suggestion card. */
export class SuggestionStateMachine extends TransitionStateMachine<SuggestionState> {
  constructor() {
    super({
      initial: "pending",
      transitions: SUGGESTION_STATE_TRANSITIONS,
      name: "SuggestionStateMachine",
      logTag: "SuggestionStateMachine",
      createError: (from, to, allowed) => new InvalidSuggestionTransitionError(from, to, allowed),
    });
  }

  /** `true` when state is terminal (no further transitions possible). */
  get isTerminal(): boolean {
    return SUGGESTION_STATE_TRANSITIONS[this.current].length === 0;
  }

  /** `true` when an async resolution is in-flight. */
  get isResolving(): boolean {
    return this.current === "resolving";
  }
}

/**
 * Maps a `SuggestionActionResult.status` to the corresponding `SuggestionState`.
 *
 * - `"cc-not-found"` and `"not-found"` both map to `"error"` (retryable).
 *   The taskpane distinguishes `"cc-not-found"` visually before calling this function.
 */
export function mapResultStatusToState(status: SuggestionActionResult["status"]): SuggestionState {
  switch (status) {
    case "accepted":
      return "accepted";
    case "rejected":
      return "rejected";
    case "unobservable":
      return "unobservable";
    case "identity-lost":
      return "identity-lost";
    case "ambiguous-location":
      return "ambiguous-location";
    case "mixed-group":
      return "mixed-group";
    case "cc-not-found":
      return "error";
    case "not-found":
      return "error";
    case "error":
      return "error";
  }
}
