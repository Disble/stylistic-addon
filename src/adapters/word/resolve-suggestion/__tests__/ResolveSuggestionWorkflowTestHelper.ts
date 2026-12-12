import { vi } from "vitest";
import type { DocumentReviewState } from "../../../../domain/review/DocumentReviewStateMachine";
import type { IResolutionObservabilityPort } from "../../../../domain/ports";
import type { Suggestion } from "../../../../domain/suggestion/Suggestion.types";

/**
 * Builds a review-state snapshot with the given number of pending Stylistic artifacts.
 *
 * @param pendingStylisticArtifacts - Pending artifact count carried by the snapshot.
 * @returns A normalized snapshot whose derived flag follows the count.
 */
export function makeReviewState(pendingStylisticArtifacts: number): DocumentReviewState {
  return {
    pendingStylisticArtifacts,
    hasPendingStylisticArtifacts: pendingStylisticArtifacts > 0,
    trackChangesActive: true,
  };
}

/**
 * Builds a valid replace-style track-change suggestion for workflow tests.
 *
 * @param overrides - Fields that replace the defaults of the fixture.
 * @returns A suggestion that satisfies the tracked-change contract unless overridden.
 */
export function makeWorkflowSuggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  return {
    id: "s-workflow",
    context: "El texto original.",
    anchor: "original",
    suggestedText: "nuevo",
    justification: "Evita ambigüedad.",
    category: "claridad",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/**
 * Builds an observability port whose calls can be asserted and optionally rejected.
 *
 * @param failure - When provided, both port methods reject with this value.
 * @returns A port made of spies.
 */
export function makeObservabilityPortSpy(failure?: unknown): IResolutionObservabilityPort {
  const settle = async () => {
    if (failure !== undefined) {
      throw failure;
    }
  };
  return {
    emitEvent: vi.fn(settle),
    captureSnapshot: vi.fn(settle),
  };
}
