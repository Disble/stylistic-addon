import type * as React from "react";
import type { ClassSlots } from "../../ClassSlots";

/** Props required to render the empty-state hero wrapper. */
export type HeroEmptyStateProps = Readonly<{
  children: React.ReactNode;
  /** A line under the invitation, such as "Revisión cerrada."; none when omitted. */
  statusMessage?: string;
}>;

/** Griffel class slots consumed by the hero empty state. */
export type HeroEmptyStateClasses = ClassSlots<
  | "root"
  | "illustrationWrapper"
  | "illustration"
  | "sparkle1"
  | "sparkle2"
  | "sparkle3"
  | "title"
  | "subtitle"
  | "status"
  | "actions"
>;
