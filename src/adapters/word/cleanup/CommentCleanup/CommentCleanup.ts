/* global Word, console */

import type { CleanupPreview } from "../../../../domain/suggestion/SuggestionResolutionWorkflow";
import { surveyStylisticComments } from "./CommentCleanup.helpers";
import type { CleanupPreviewOptions } from "./CommentCleanup.types";

/**
 * Comment cleanup — Range Colocation pattern for orphaned comment removal.
 *
 * Deletes Stylistic comments that are no longer anchored to an active
 * Stylistic suggestion Content Control. Uses `Range.compareLocationWith()` to
 * determine whether a comment is still spatially colocated with a
 * `stylistic:` tagged Content Control. The document itself is
 * the source of truth — no in-memory registry is needed and no cross-session
 * state is required.
 *
 * Algorithm:
 * 1. Load all Stylistic comments and all Content Controls.
 * 2. Filter CCs by the `stylistic:` tag prefix.
 * 3. Short-circuit: if no such CCs exist, delete all Stylistic comments.
 * 4. Get document ranges for each comment and each active CC.
 * 5. Compare every comment range against every CC range (spatial matrix).
 * 6. Delete comments with no overlapping CC; keep the rest.
 *
 * Never touches comments authored by anyone other than "Stylistic".
 *
 * @module CommentCleanup
 */

/**
 * Counts Stylistic comments that a cleanup would delete or keep, running on an
 * existing request context so callers can fold the preview into a larger host
 * batch instead of opening a separate `Word.run`.
 *
 * `excludeCommentId` leaves out a comment the caller is about to delete itself.
 *
 * @returns Counts of deletable and kept Stylistic comments.
 */
export async function computeCleanupPreview(
  context: Word.RequestContext,
  options: CleanupPreviewOptions = {}
): Promise<CleanupPreview> {
  const survey = await surveyStylisticComments(context, {
    ...options,
    commentSelect: "authorName,content,id",
  });

  return {
    deletable: survey.orphans.length,
    kept: survey.stylisticComments.length - survey.orphans.length,
  };
}

/**
 * Dry-run of the cleanup in its own `Word.run`.
 *
 * @returns Counts of deletable and kept Stylistic comments.
 */
export async function getCleanupPreview(): Promise<CleanupPreview> {
  return Word.run((context) => computeCleanupPreview(context));
}

/**
 * Deletes Stylistic comments that are no longer colocated with an active
 * `stylistic:` Content Control.
 *
 * @returns Counts of deleted and kept Stylistic comments.
 */
export async function cleanupResolvedComments(): Promise<{
  deleted: number;
  kept: number;
}> {
  console.log("🧽 [CommentCleanup] Iniciando limpieza de comentarios resueltos...");

  return Word.run(async (context) => {
    const survey = await surveyStylisticComments(context, { commentSelect: "authorName,content" });
    const deleted = survey.orphans.length;
    const kept = survey.stylisticComments.length - deleted;

    if (survey.stylisticComments.length === 0) {
      return { deleted: 0, kept: 0 };
    }

    for (const comment of survey.orphans) {
      comment.delete();
    }

    // Sync 4: execute deletes
    await context.sync();
    console.log(
      survey.withoutActiveControls
        ? `🧽 [CommentCleanup] ${deleted} eliminados (sin CCs activos)`
        : `🧽 [CommentCleanup] ${deleted} eliminados, ${kept} conservados`
    );
    return { deleted, kept };
  });
}
