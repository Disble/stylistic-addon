import type { DocumentSnapshot } from "./addressing/DocumentSnapshot.types";

/**
 * Result of the text-source resolution step at the start of the analysis
 * pipeline.
 */
export interface TextSource {
  /** The plain text to analyze, derived from `snapshot`. */
  text: string;

  /** Whether the text was read from the user's current selection. */
  isSelection: boolean;

  /** Stable add-in-generated UUID persisted in the active Word document. */
  documentUuid: string;

  /** The document's file name without its extension; absent for an unsaved document. */
  documentTitle?: string;

  /** The paragraphs `text` was derived from; suggestions are addressed against it. */
  snapshot: DocumentSnapshot;
}
