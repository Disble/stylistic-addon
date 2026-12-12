import type { ActionButtonSectionClasses } from "../ActionButtonSection";

/** Props required to render the disable-track-changes call to action. */
export type DisableTrackChangesSectionProps = Readonly<{
  isLoading: boolean;
  isVisible: boolean;
  onDisableTrackChanges: () => Promise<void> | void;
}>;

/** Griffel class slots consumed by the disable-track-changes section. */
export type DisableTrackChangesSectionClasses = ActionButtonSectionClasses;
