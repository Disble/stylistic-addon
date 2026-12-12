/* global Word */

import type { DocumentReviewState } from "../../domain/review/DocumentReviewStateMachine";
import { STYLISTIC_TAG_PREFIX } from "../../infrastructure/config";
import { DocumentReviewStateInspector } from "./resolve-suggestion/DocumentReviewStateInspector";

/**
 * Owns document review state and Track Changes lifecycle concerns. It reuses
 * the review-state inspector, counting every Stylistic tag (operational
 * wrappers included) as a pending artifact.
 */
export class WordTrackChangesAdapter extends DocumentReviewStateInspector {
  /** Counts every Stylistic-prefixed content control as pending. */
  protected override isPendingArtifactTag(tag: string): boolean {
    return tag.startsWith(STYLISTIC_TAG_PREFIX);
  }

  /** Returns the current Track Changes activation state for the document. */
  async loadTrackChangesActive(context: Word.RequestContext): Promise<boolean> {
    context.document.load("changeTrackingMode");
    await context.sync();
    return context.document.changeTrackingMode !== Word.ChangeTrackingMode.off;
  }

  /** Reads the authoritative document-derived review state in the current batch. */
  async inspectDocumentReviewState(context: Word.RequestContext): Promise<DocumentReviewState> {
    return this.inspect(context);
  }

  /** Enables Track Changes once, lazily, before the first real insertion. */
  async ensureTrackChangesActive(context: Word.RequestContext): Promise<boolean> {
    const alreadyActive = await this.loadTrackChangesActive(context);
    if (alreadyActive) {
      return false;
    }

    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    await context.sync();
    return true;
  }

  /** Returns the current document-derived Stylistic review state. */
  async getDocumentReviewState(): Promise<DocumentReviewState> {
    return Word.run((context) => this.inspectDocumentReviewState(context));
  }

  /** Disables Track Changes only when the user explicitly requests it. */
  async disableTrackChanges(): Promise<void> {
    await Word.run(async (context) => {
      context.document.changeTrackingMode = Word.ChangeTrackingMode.off;
      await context.sync();
    });
  }
}
