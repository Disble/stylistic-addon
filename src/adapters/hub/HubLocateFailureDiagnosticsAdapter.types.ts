/** Word host details sent with each report (`Office.context.diagnostics`). */
export type LocateFailureHostInfo = {
  platform: string;
  version: string;
};

/** Runtime facts about the add-in, injected by the composition root. */
export type LocateFailureRuntimeInfo = {
  addinVersion: string;
  /** Read lazily on each report; may throw before Office is ready. */
  readHost: () => LocateFailureHostInfo;
};

/** Body of `POST /diagnostics/locate-failures` (hub API v1, strict). */
export type LocateFailureRequestBody = {
  suggestionId: string;
  documentId: string;
  stage: "context" | "anchor" | "unknown";
  message: string;
  observedText?: string;
  addinVersion: string;
  host: LocateFailureHostInfo;
};
