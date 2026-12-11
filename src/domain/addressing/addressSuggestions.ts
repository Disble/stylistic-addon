import type { SuggestionApplicationFailure } from "../DocumentApplication.types";
import type { Suggestion } from "../suggestion/Suggestion.types";
import {
  CONFLICT_MESSAGE,
  UNSUPPORTED_PARAGRAPH_EDIT_MESSAGE,
} from "./addressSuggestions.constants";
import { contains, findAnchorSpan, intersects } from "./addressSuggestions.helpers";
import type { TextSpan } from "./addressSuggestions.types";
import { buildAnalysisText } from "./buildAnalysisText";
import type {
  AddressedSuggestion,
  AddressingResult,
  DocumentSnapshot,
} from "./DocumentSnapshot.types";

/**
 * Places each suggestion at one exact span of one paragraph of the snapshot,
 * or refuses it. Suggestions are judged in the order received; a conflict is
 * decided only against suggestions already addressed.
 */
export function addressSuggestions(
  snapshot: DocumentSnapshot,
  suggestions: Suggestion[]
): AddressingResult {
  const analysis = buildAnalysisText(snapshot);
  const addressed: AddressedSuggestion[] = [];
  const failures: SuggestionApplicationFailure[] = [];
  const taken: TextSpan[] = [];

  for (const suggestion of suggestions) {
    const found = findAnchorSpan(suggestion, analysis.text);
    if ("reason" in found) {
      const { reason, message, stage } = found;
      failures.push({ suggestion, reason, message, ...(stage && { locateFailure: { stage } }) });
      continue;
    }

    const paragraph = analysis.paragraphs.find((candidate) => contains(candidate, found));
    if (!paragraph) {
      failures.push({
        suggestion,
        reason: "unsupported-paragraph-edit",
        message: UNSUPPORTED_PARAGRAPH_EDIT_MESSAGE,
      });
      continue;
    }

    if (taken.some((other) => intersects(other, found))) {
      failures.push({ suggestion, reason: "conflict", message: CONFLICT_MESSAGE });
      continue;
    }

    taken.push(found);
    const offset = found.start - paragraph.start;
    const length = found.end - found.start;
    const text = snapshot.paragraphs.find((entry) => entry.key === paragraph.key)?.text ?? "";
    addressed.push({
      suggestion,
      address: { paragraphKey: paragraph.key, offset, length },
      targetText: text.slice(offset, offset + length),
    });
  }

  return { addressed, failures };
}
