import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import { isOverlappingRelation } from "../cleanup/CommentCleanup";
import { SuggestionArtifactLocator } from "../location/SuggestionArtifactLocator";
import { isStylisticComment } from "../StylisticCommentBuilder";
import type { ColocatedCommentContext, LocatedSuggestionArtifacts } from "./ResolutionContext";

/** Finds the exact Word artifacts for one operational-wrapper resolution workflow. */
export class SuggestionLocator {
  private readonly artifactLocator = new SuggestionArtifactLocator();

  constructor(private readonly suggestion: Suggestion) {}

  /** Finds the unique comment-only anchor Content Control using its canonical tag. */
  async locateCommentOnlyArtifacts(
    context: Word.RequestContext
  ): Promise<LocatedSuggestionArtifacts> {
    return this.locateAndLog(
      "comment-only lookup",
      () => this.artifactLocator.locateCommentOnlyArtifact(context, this.suggestion),
      () => ""
    );
  }

  /** Finds a single strict operational wrapper and rejects ambiguous duplicates before mutation. */
  async locateResolutionArtifacts(
    context: Word.RequestContext
  ): Promise<LocatedSuggestionArtifacts> {
    return this.locateAndLog(
      "strict operational lookup",
      () => this.artifactLocator.locateOperationalWrapper(context, this.suggestion),
      (result) => ` selected=${result.selectedCc ? 1 : 0}`
    );
  }

  /** Runs one artifact lookup and logs its candidate count and status. */
  private async locateAndLog(
    label: string,
    lookup: () => Promise<LocatedSuggestionArtifacts>,
    describeSelection: (result: LocatedSuggestionArtifacts) => string
  ): Promise<LocatedSuggestionArtifacts> {
    const result = await lookup();

    console.log(
      `🎯 [SuggestionLocator] ${label} suggestionId="${this.suggestion.id}" candidates=${result.candidates.length}${describeSelection(result)} status=${result.locateStatus}`
    );

    return result;
  }

  /** Finds the Stylistic comment colocated with the suggestion CC range. */
  async findColocatedStylisticComment(
    context: Word.RequestContext,
    cc: Word.ContentControl
  ): Promise<ColocatedCommentContext | null> {
    const comments = context.document.body.getComments();
    comments.load({ select: "authorName,content,id" });
    await context.sync();

    const stylisticComments = comments.items.filter(isStylisticComment);
    const ccRange = cc.getRange();
    const commentRanges = stylisticComments.map((comment) => comment.getRange());
    const locationResults = commentRanges.map((commentRange) =>
      commentRange.compareLocationWith(ccRange)
    );

    await context.sync();

    for (let index = 0; index < stylisticComments.length; index += 1) {
      if (isOverlappingRelation(locationResults[index].value as string)) {
        return { comment: stylisticComments[index], range: commentRanges[index] };
      }
    }

    return null;
  }
}
