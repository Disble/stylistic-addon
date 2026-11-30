import type {
  ObservedTextUnavailableReason,
  SuggestionApplicationFailureReason,
} from "../../domain/DocumentApplication.types";

/** Word host details sent with each report (`Office.context.diagnostics`). */
export type ApplyFailureHostInfo = {
  platform: string;
  version: string;
};

/** Runtime facts about the add-in, injected by the composition root. */
export type ApplyFailureRuntimeInfo = {
  addinVersion: string;
  /** Read lazily on each report; may throw before Office is ready. */
  readHost: () => ApplyFailureHostInfo;
};

/** Body of `POST /diagnostics/apply-failures` (hub API v1, strict). */
export type ApplyFailureRequestBody = {
  suggestionId: string;
  documentId: string;
  reason: SuggestionApplicationFailureReason;
  stage: "context" | "anchor" | "unknown";
  message: string;
  observedText?: string;
  rebasedContext?: string;
  observedTextUnavailable?: ObservedTextUnavailableReason;
  appliedBefore?: string[];
  addinVersion: string;
  host: ApplyFailureHostInfo;
};
