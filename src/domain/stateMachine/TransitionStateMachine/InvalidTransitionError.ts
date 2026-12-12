/**
 * Raised by a transition machine when asked for a transition its table forbids.
 * Concrete machines subclass it to expose their own error type.
 */
export class InvalidTransitionError extends Error {
  constructor(machine: string, from: string, to: string, allowed: readonly string[]) {
    super(
      `[${machine}] Invalid transition: "${from}" → "${to}". ` + `Allowed: [${allowed.join(", ")}]`
    );
    this.name = "InvalidTransitionError";
  }
}
