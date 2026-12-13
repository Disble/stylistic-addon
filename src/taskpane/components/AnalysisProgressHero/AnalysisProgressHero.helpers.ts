import type { TaskpaneAsyncAnalysisSessionState } from "../../TaskpaneAsyncAnalysisSession";
import { INSTRUCTIONS_EXCERPT_MAX_LENGTH } from "./AnalysisProgressHero.constants";

/** Which actions the async session lets the user take: cancelling a polled run, or querying a failed one again. */
export function resolveHeroActions(session: TaskpaneAsyncAnalysisSessionState): {
  canCancel: boolean;
  canRetryQuery: boolean;
} {
  return {
    canCancel: session.phase === "polling" && session.activeAnalysisId !== null,
    canRetryQuery: session.phase === "retryable-failure" && session.retryableAnalysisId !== null,
  };
}

/**
 * Turns the user's stored correction instructions into the excerpt the waiting
 * screen quotes: one line of text, cut when very long. `null` when the user
 * has none, so the excerpt stays hidden.
 */
export function toInstructionsExcerpt(instructions: string | null): string | null {
  const text = (instructions ?? "").replace(/\s+/g, " ").trim();
  if (text === "") {
    return null;
  }
  return text.length > INSTRUCTIONS_EXCERPT_MAX_LENGTH
    ? `${text.slice(0, INSTRUCTIONS_EXCERPT_MAX_LENGTH).trimEnd()}…`
    : text;
}
