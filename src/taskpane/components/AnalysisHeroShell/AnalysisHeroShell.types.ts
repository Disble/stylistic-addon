import type * as React from "react";
import type { ClassSlots } from "../../ClassSlots";

/** Props required to render the shared hero shell used by analysis states. */
export type AnalysisHeroShellProps = Readonly<{
  sectionLabelledById: string;
  testId: string;
  title: string;
  message: string;
  illustration: React.ReactNode;
  messageSupplement?: React.ReactNode;
  actions?: React.ReactNode;
  dataRetryKind?: string;
}>;

/** Griffel class slots consumed by the shared analysis hero shell. */
export type AnalysisHeroShellClasses = ClassSlots<
  "root" | "illustrationWrapper" | "copy" | "title" | "message" | "actions"
>;
