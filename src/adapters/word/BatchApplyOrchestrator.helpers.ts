import type {
  ApplyMutationPatch,
  CommandResult,
  SuggestionApplicationFailureReason,
} from "../../domain/DocumentApplication.types";
import type { Suggestion } from "../../domain/suggestion/Suggestion.types";
import type { ChangeSite } from "./BatchApplyOrchestrator.types";

/** Returns true when two hints belong to the same comparable snapshot scope. */
export function areComparableSnapshotHints(
  left: Suggestion["positionHint"],
  right: Suggestion["positionHint"]
): left is NonNullable<Suggestion["positionHint"]> {
  return (
    left?.source === "snapshot" &&
    right?.source === "snapshot" &&
    left.snapshotVersion === right.snapshotVersion &&
    left.paragraphId === right.paragraphId
  );
}

/**
 * Orders suggestions from the last context in the document to the first, so
 * applying one never edits text inside a context still waiting to be found.
 * Contexts that end later go first; on a tie, the one that starts later. A
 * suggestion whose context is not in the text goes last, keeping its order.
 */
export function sortByContextPosition(
  suggestions: Suggestion[],
  documentText: string
): Suggestion[] {
  const text = normalizeLineBreaks(documentText);
  const located = suggestions.map((suggestion) => {
    const context = normalizeLineBreaks(suggestion.context);
    const start = text.indexOf(context);
    return { suggestion, start, end: start + context.length };
  });

  return located
    .sort((left, right) => {
      if (left.start < 0 || right.start < 0) {
        return Number(left.start < 0) - Number(right.start < 0);
      }

      return right.end - left.end || right.start - left.start;
    })
    .map(({ suggestion }) => suggestion);
}

/** Infers a stable failure reason from a failed command result. */
export function inferApplicationFailureReason(
  commandResult: CommandResult
): SuggestionApplicationFailureReason {
  if (commandResult.locateFailure) {
    return "not-found";
  }

  const message = commandResult.error?.toLowerCase() ?? "";

  if (
    message.includes("anchor no encontrado") ||
    message.includes("texto original no encontrado")
  ) {
    return "not-found";
  }

  if (message.includes("cc existente") || message.includes("content control")) {
    return "covered-by-existing-cc";
  }

  return "command-error";
}

/**
 * Records, for each pending suggestion whose context contains the text an apply
 * just changed, that context as Word now exposes it. The suggestions themselves
 * are never modified; `rebasedContexts` maps suggestion id to rebased context.
 */
export function rebasePendingContexts(
  pendingSuggestions: Suggestion[],
  applied: Suggestion,
  patch: ApplyMutationPatch,
  rebasedContexts: Map<string, string>
): void {
  if (!patch.observedText) {
    return;
  }

  for (const pending of pendingSuggestions) {
    const rebased = rebaseContextAfterMutation(
      { anchor: pending.anchor, context: rebasedContexts.get(pending.id) ?? pending.context },
      { anchor: applied.anchor, suggestedText: applied.suggestedText ?? "" },
      patch.originalText,
      patch.observedText
    );
    if (rebased !== undefined) {
      rebasedContexts.set(pending.id, rebased);
    }
  }
}

/**
 * Returns the pending context as it reads after one applied change inside it,
 * or `undefined` when the context needs no rebase or cannot be rebased safely.
 *
 * `paragraphAfter` is what Word exposes, which with Track Changes holds both
 * the inserted and the deleted side. Fails closed: the change must sit at
 * exactly one place of `paragraphBefore`, fully inside the pending context,
 * away from the pending anchor, and must not bring a copy of that anchor.
 */
export function rebaseContextAfterMutation(
  pending: { anchor: string; context: string },
  applied: { anchor: string; suggestedText: string },
  paragraphBefore: string,
  paragraphAfter: string
): string | undefined {
  const change = findSingleChangeSite(applied, paragraphBefore, paragraphAfter);
  if (!change) {
    return undefined;
  }

  const contextStart = paragraphBefore.indexOf(pending.context);
  const anchorInContext = pending.context.indexOf(pending.anchor);
  if (contextStart < 0 || anchorInContext < 0 || pending.anchor.length === 0) {
    return undefined;
  }

  const contextEnd = contextStart + pending.context.length;
  if (change.start < contextStart || change.endBefore > contextEnd) {
    return undefined;
  }

  const anchorStart = contextStart + anchorInContext;
  const anchorEnd = anchorStart + pending.anchor.length;
  if (anchorStart < change.endBefore && change.start < anchorEnd) {
    return undefined;
  }

  if (occursInside(pending.anchor, paragraphAfter, change.start, change.endAfter)) {
    return undefined;
  }

  return paragraphAfter.slice(contextStart, contextEnd + change.endAfter - change.endBefore);
}

/**
 * Finds the one occurrence of the applied anchor whose replacement explains
 * `paragraphAfter`: same text before and after it, and the suggested text in
 * between. Zero or several such occurrences mean the change is not understood.
 */
function findSingleChangeSite(
  applied: { anchor: string; suggestedText: string },
  paragraphBefore: string,
  paragraphAfter: string
): ChangeSite | undefined {
  if (applied.anchor.length === 0 || paragraphBefore === paragraphAfter) {
    return undefined;
  }

  const sites: ChangeSite[] = [];
  let start = paragraphBefore.indexOf(applied.anchor);
  while (start >= 0) {
    const endBefore = start + applied.anchor.length;
    const endAfter = paragraphAfter.length - (paragraphBefore.length - endBefore);
    if (
      endAfter >= start &&
      paragraphAfter.startsWith(paragraphBefore.slice(0, start)) &&
      paragraphAfter.endsWith(paragraphBefore.slice(endBefore)) &&
      paragraphAfter.slice(start, endAfter).includes(applied.suggestedText)
    ) {
      sites.push({ start, endBefore, endAfter });
    }
    start = paragraphBefore.indexOf(applied.anchor, start + 1);
  }

  return sites.length === 1 ? sites[0] : undefined;
}

/** Returns true when an occurrence of `needle` touches `[start, end)` of `text`. */
function occursInside(needle: string, text: string, start: number, end: number): boolean {
  let index = text.indexOf(needle);
  while (index >= 0) {
    if (index < end && start < index + needle.length) {
      return true;
    }
    index = text.indexOf(needle, index + 1);
  }
  return false;
}

/** Word separates paragraphs with `\r`; analyzed text may use `\n` or `\r\n`. */
function normalizeLineBreaks(value: string): string {
  return value.replace(/\r\n?/g, "\n");
}
