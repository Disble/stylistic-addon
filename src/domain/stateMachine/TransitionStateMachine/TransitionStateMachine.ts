/* global console */

import { InvalidTransitionError } from "./InvalidTransitionError";
import type { TransitionMachineConfig } from "./TransitionStateMachine.types";

/**
 * Table-driven state machine shared by every lifecycle that is described by an
 * explicit transition table. Invalid transitions throw and valid ones are logged.
 * Concrete machines configure it with their own table and add their own queries.
 */
export class TransitionStateMachine<S extends string> {
  protected current: S;

  constructor(private readonly config: TransitionMachineConfig<S>) {
    this.current = config.initial;
  }

  /** The current state. */
  get state(): S {
    return this.current;
  }

  /** Returns `true` if the given transition is valid from the current state. */
  canTransition(to: S): boolean {
    return this.config.transitions[this.current].includes(to);
  }

  /**
   * Transitions to the given state.
   * @throws {InvalidTransitionError} Or the machine's own error type when not valid.
   */
  transition(to: S): void {
    if (!this.canTransition(to)) {
      const allowed = this.config.transitions[this.current];
      throw this.config.createError
        ? this.config.createError(this.current, to, allowed)
        : new InvalidTransitionError(this.config.name, this.current, to, allowed);
    }
    if (this.current === to) {
      return;
    }
    console.log(`🔄 [${this.config.logTag}] ${this.current} → ${to}`);
    this.current = to;
  }

  /** Returns to the initial state. Idempotent — safe to call from any state. */
  reset(): void {
    console.log(`🔄 [${this.config.logTag}] reset → ${this.config.initial} (was: ${this.current})`);
    this.current = this.config.initial;
  }
}
