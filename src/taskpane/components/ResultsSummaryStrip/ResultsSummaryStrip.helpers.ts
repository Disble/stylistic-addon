import type { ProfileStatus } from "../../../domain/analysis/Analysis.types";
import {
  RESULTS_STRIP_PROFILE_DONE,
  RESULTS_STRIP_PROFILE_PENDING,
  RESULTS_STRIP_REVIEW_NOTE,
} from "./ResultsSummaryStrip.constants";
import type { ResultsStripCopy } from "./ResultsSummaryStrip.types";

/**
 * Writes the two lines of the summary strip: how many changes were marked, and
 * how the style profile stands. A hub that did not report the profile, or
 * failed to update it, gets no sentence about it.
 */
export function buildResultsStripCopy(
  markedCount: number,
  profile: ProfileStatus | undefined
): ResultsStripCopy {
  const profileNote =
    profile === "pending"
      ? RESULTS_STRIP_PROFILE_PENDING
      : profile === "updated" || profile === "unchanged"
        ? RESULTS_STRIP_PROFILE_DONE
        : "";
  return {
    title: `${markedCount} ${markedCount === 1 ? "cambio marcado" : "cambios marcados"} en tu documento`,
    note: [RESULTS_STRIP_REVIEW_NOTE, profileNote].filter(Boolean).join(" "),
  };
}
