/* global Word, console, OfficeExtension */

import { isStylisticComment } from "../../StylisticCommentBuilder";
import { STYLISTIC_TAG_PREFIX } from "../../../../infrastructure/config";
import { OVERLAPPING_RELATIONS } from "./CommentCleanup.constants";
import type { CommentSurvey, CommentSurveyOptions } from "./CommentCleanup.types";

/**
 * Tells whether a Word `LocationRelation` indicates spatial overlap.
 *
 * @param relation - The relation name reported by `compareLocationWith`.
 * @returns True when the two ranges share any text.
 */
export function isOverlappingRelation(relation: string): boolean {
  return OVERLAPPING_RELATIONS.includes(relation);
}

/**
 * Surveys the document on an existing request context (Range Colocation):
 * loads comments and content controls, resolves their ranges and compares
 * every comment against every Stylistic content control, in the same sync
 * sequence both the preview and the real cleanup rely on.
 *
 * @param context - The request context the caller already owns.
 * @param options - Comment load selection and an optional comment to leave out.
 * @returns The Stylistic comments, whether any content control is active, and the orphans.
 */
export async function surveyStylisticComments(
  context: Word.RequestContext,
  options: CommentSurveyOptions
): Promise<CommentSurvey> {
  // Sync 1: load collections
  const comments = context.document.body.getComments();
  const allCCs = context.document.contentControls;
  comments.load({ select: options.commentSelect });
  allCCs.load({ select: "tag" });
  await context.sync();

  const stylisticComments = comments.items
    .filter(isStylisticComment)
    .filter((comment) => !options.excludeCommentId || comment.id !== options.excludeCommentId);

  // Pre-filter: find all active Stylistic Content Controls (JS-side prefix
  // filter — Office.js getByTag() is exact-match only, no prefix query).
  const stylisticCCs = allCCs.items.filter((cc) => (cc.tag ?? "").startsWith(STYLISTIC_TAG_PREFIX));

  console.log(
    `🧽 [CommentCleanup] ${stylisticComments.length} comentarios Stylistic, ` +
      `${stylisticCCs.length} CCs Stylistic activos`
  );

  if (stylisticComments.length === 0) {
    return { stylisticComments, withoutActiveControls: stylisticCCs.length === 0, orphans: [] };
  }

  // Sync 2: get ranges for comments and CCs
  const commentRanges = stylisticComments.map((c) => c.getRange());
  const ccRanges = stylisticCCs.map((cc) => cc.getRange());
  await context.sync();

  // Short-circuit: no active Stylistic CCs → every Stylistic comment is an orphan
  if (stylisticCCs.length === 0) {
    return { stylisticComments, withoutActiveControls: true, orphans: stylisticComments };
  }

  // Sync 3: build spatial comparison matrix (comments × CCs)
  const comparisons: OfficeExtension.ClientResult<Word.LocationRelation>[][] = [];
  for (let i = 0; i < commentRanges.length; i++) {
    comparisons[i] = [];
    for (let j = 0; j < ccRanges.length; j++) {
      comparisons[i][j] = commentRanges[i].compareLocationWith(ccRanges[j]);
    }
  }
  await context.sync();

  // Evaluate colocation: keep comments overlapping a CC; the rest are orphans
  const orphans = stylisticComments.filter(
    (_, i) => !ccRanges.some((__, j) => isOverlappingRelation(comparisons[i][j].value as string))
  );

  return { stylisticComments, withoutActiveControls: false, orphans };
}
