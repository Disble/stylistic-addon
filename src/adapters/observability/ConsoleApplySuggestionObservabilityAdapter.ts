/* global console */

import type { ApplySuggestionRangeCandidateDiagnostics } from "./ConsoleApplySuggestionObservabilityAdapter.types";

/** Best-effort console diagnostics for apply-suggestion Word mutations. */
export class ConsoleApplySuggestionObservabilityAdapter {
  /** Emits that Word `insertText` was issued and resolver diagnostics follow. */
  logInsertTextIssued(commandId: string): void {
    console.log(
      `🔎 [ApplySuggestionCommand] "${commandId}": insertText issued; entering annotation resolver`
    );
  }

  /** Emits a post-mutation failure where metadata range isolation failed. */
  warnPostMutationIsolationFailure(commandId: string): void {
    console.warn(
      `⚠️ [ApplySuggestionCommand] "${commandId}": mutation completed but annotation range was not isolated`
    );
  }

  /** Emits parent content-control state before wrapper resolution. */
  logParentContentControl(
    commandId: string,
    diagnostics: {
      hasParentContentControl: boolean;
      tag: string;
      title: string;
    }
  ): void {
    console.log(
      `🔎 [ApplySuggestionCommand] "${commandId}": parent content control before wrapper resolution`,
      diagnostics
    );
  }

  /** Emits operational wrapper creation diagnostics. */
  logCreatingOperationalWrapper(
    commandId: string,
    diagnostics: { trackChangesOwnership: string }
  ): void {
    console.log(
      `🔎 [ApplySuggestionCommand] "${commandId}": creating operational wrapper`,
      diagnostics
    );
  }

  /** Emits a non-operational Stylistic content-control coverage warning. */
  warnNonOperationalStylisticContentControl(
    commandId: string,
    diagnostics: { existingTag: string }
  ): void {
    console.warn(
      `⚠️ [ApplySuggestionCommand] "${commandId}": anchor covered by non-operational Stylistic CC`,
      diagnostics
    );
  }

  /** Emits an operational wrapper identity mismatch warning. */
  warnOperationalWrapperIdentityMismatch(
    commandId: string,
    diagnostics: { existingTag: string; title: string }
  ): void {
    console.warn(
      `⚠️ [ApplySuggestionCommand] "${commandId}": operational wrapper identity mismatch`,
      diagnostics
    );
  }

  /** Emits operational wrapper reuse diagnostics. */
  logReusingOperationalWrapper(
    commandId: string,
    diagnostics: { existingTag: string; title: string }
  ): void {
    console.log(
      `🔎 [ApplySuggestionCommand] "${commandId}": reusing operational wrapper`,
      diagnostics
    );
  }

  /** Emits the reviewed-text shape of the range a replace returned. */
  logResolverCandidate(
    commandId: string,
    label: string,
    diagnostics: ApplySuggestionRangeCandidateDiagnostics
  ): void {
    console.log(`🔎 [ApplySuggestionCommand] "${commandId}": resolver ${label}`, diagnostics);
  }
}

/** Shared console apply-suggestion observability adapter. */
export const applySuggestionObservability = new ConsoleApplySuggestionObservabilityAdapter();
