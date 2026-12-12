import type { AddressedSuggestion } from "../../../domain/addressing/DocumentSnapshot.types";

/** Whether applying the target needs Track Changes on. */
export function isTrackChange(target: AddressedSuggestion): boolean {
  return target.suggestion.type === "track-change";
}
