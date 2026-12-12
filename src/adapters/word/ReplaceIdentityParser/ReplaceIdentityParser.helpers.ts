import type {
  ReplaceSuggestionIdentity,
  Suggestion,
} from "../../../domain/suggestion/Suggestion.types";
import { TrackChangeSubtypeResolver } from "../apply-suggestion/TrackChangeSubtypeResolver";

/** Resolves the normalized persisted track-change subtype for one suggestion. */
export function resolvePersistedTrackChangeSubtype(suggestion: Suggestion): string {
  const subtypeResolution = new TrackChangeSubtypeResolver().resolve(suggestion);
  return subtypeResolution.subtype === "insert" ? "replace" : subtypeResolution.subtype;
}

/**
 * Checks that an identity carries a non-empty group id and a group position
 * that fits inside the group size.
 *
 * @param identity - The persisted identity to inspect.
 * @returns True when the group id, index and size are consistent.
 */
export function hasValidGroup(identity: ReplaceSuggestionIdentity): boolean {
  return (
    identity.groupId.trim().length > 0 &&
    Number.isInteger(identity.groupIndex) &&
    identity.groupIndex >= 0 &&
    Number.isInteger(identity.groupSize) &&
    identity.groupSize >= 1 &&
    identity.groupIndex < identity.groupSize
  );
}
