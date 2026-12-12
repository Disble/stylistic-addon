/** Options for computing a cleanup preview on an existing request context. */
export type CleanupPreviewOptions = {
  /** Id of a Stylistic comment that is about to be deleted and must not be counted. */
  excludeCommentId?: string;
};

/** Inputs of the shared comment/content-control survey. */
export type CommentSurveyOptions = CleanupPreviewOptions & {
  /** Comma-separated Office.js `select` list used to load the comments. */
  commentSelect: string;
};

/** Outcome of the shared survey: which Stylistic comments have no active content control. */
export type CommentSurvey = {
  /** Stylistic comments in document order. */
  stylisticComments: Word.Comment[];
  /** True when no active Stylistic content control exists. */
  withoutActiveControls: boolean;
  /** Stylistic comments that overlap no active content control. */
  orphans: Word.Comment[];
};
