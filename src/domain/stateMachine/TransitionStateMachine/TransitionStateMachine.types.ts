/** Configuration that turns the generic transition machine into one concrete machine. */
export interface TransitionMachineConfig<S extends string> {
  /** State a fresh or reset machine starts in. */
  readonly initial: S;
  /** Explicit transition table: every state lists the states reachable from it. */
  readonly transitions: Readonly<Record<S, readonly S[]>>;
  /** Name used in the invalid-transition error message. */
  readonly name: string;
  /** Tag prefixed to transition log lines. */
  readonly logTag: string;
  /** Builds the error thrown for an invalid transition; defaults to `InvalidTransitionError`. */
  readonly createError?: (from: S, to: S, allowed: readonly S[]) => Error;
}
