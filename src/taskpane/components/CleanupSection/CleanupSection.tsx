import * as React from "react";
import { BroomRegular } from "@fluentui/react-icons";
import { ActionButtonSection } from "../ActionButtonSection";
import { CLEANUP_ACTION } from "./CleanupSection.constants";
import type { CleanupSectionProps } from "./CleanupSection.types";
import { useCleanupSection } from "./CleanupSection.hooks";

/** Renders the resolved-comments cleanup CTA. */
export function CleanupSection({
  onCleanup,
  ...state
}: CleanupSectionProps): React.JSX.Element | null {
  return (
    <ActionButtonSection
      {...CLEANUP_ACTION}
      {...state}
      classes={useCleanupSection()}
      icon={<BroomRegular aria-hidden="true" />}
      onAction={onCleanup}
    />
  );
}
