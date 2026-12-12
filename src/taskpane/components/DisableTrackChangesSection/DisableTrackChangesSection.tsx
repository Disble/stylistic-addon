import * as React from "react";
import { HistoryDismissRegular } from "@fluentui/react-icons";
import { ActionButtonSection } from "../ActionButtonSection";
import { DISABLE_TRACK_CHANGES_ACTION } from "./DisableTrackChangesSection.constants";
import type { DisableTrackChangesSectionProps } from "./DisableTrackChangesSection.types";
import { useDisableTrackChangesSection } from "./DisableTrackChangesSection.hooks";

/** Renders the "disable Track Changes" CTA, warning-styled via palette tokens. */
export function DisableTrackChangesSection({
  onDisableTrackChanges,
  ...state
}: DisableTrackChangesSectionProps): React.JSX.Element | null {
  return (
    <ActionButtonSection
      {...DISABLE_TRACK_CHANGES_ACTION}
      {...state}
      classes={useDisableTrackChangesSection()}
      icon={<HistoryDismissRegular aria-hidden="true" />}
      onAction={onDisableTrackChanges}
    />
  );
}
