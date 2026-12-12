/**
 * Returns a stand-in for a Griffel style hook result: every slot name resolves
 * to itself, so tests can assert which class a component wired to which part.
 */
export function styleSlots(): Record<string, string> {
  return new Proxy(
    {},
    { get: (_target, slot) => (typeof slot === "string" ? slot : undefined) }
  ) as Record<string, string>;
}
