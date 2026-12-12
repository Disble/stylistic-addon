import * as React from "react";

/** A React element whose props are inspected loosely by the tests. */
export type AnyElement = React.ReactElement<Record<string, any>>;

/** Walks every element reachable through the props of a rendered tree, in document order. */
function visit(node: unknown, onElement: (element: AnyElement) => void): void {
  if (Array.isArray(node)) {
    for (const child of node) {
      visit(child, onElement);
    }
    return;
  }

  if (!React.isValidElement<Record<string, unknown>>(node)) {
    return;
  }

  onElement(node as AnyElement);
  for (const [name, value] of Object.entries(node.props)) {
    if (name !== "classes") {
      visit(value, onElement);
    }
  }
}

/** Finds every element of the tree, slot props such as `actions` included, matching the predicate. */
export function findElements(
  node: unknown,
  predicate: (element: AnyElement) => boolean
): AnyElement[] {
  const found: AnyElement[] = [];
  visit(node, (element) => {
    if (predicate(element)) {
      found.push(element);
    }
  });
  return found;
}

/** Finds the elements of the tree carrying the given `data-testid`. */
export function findByTestId(node: unknown, testId: string): AnyElement[] {
  return findElements(node, (element) => element.props["data-testid"] === testId);
}

/** Returns the single element carrying the given `data-testid`, failing when there is not exactly one. */
export function getByTestId(node: unknown, testId: string): AnyElement {
  const found = findByTestId(node, testId);
  if (found.length !== 1) {
    throw new Error(`Expected one element with data-testid "${testId}", found ${found.length}.`);
  }
  return found[0];
}
