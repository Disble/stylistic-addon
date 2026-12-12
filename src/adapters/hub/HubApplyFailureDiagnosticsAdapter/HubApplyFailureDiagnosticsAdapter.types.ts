import type { ReportedApplyFailureReason } from "../../../domain/DocumentApplication.types";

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
  reason: ReportedApplyFailureReason;
  stage: "context" | "anchor" | "unknown";
  message: string;
  appliedBefore?: string[];
  addinVersion: string;
  host: ApplyFailureHostInfo;
};
