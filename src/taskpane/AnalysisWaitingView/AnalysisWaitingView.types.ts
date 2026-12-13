import type { AnalysisSection } from "../../domain/analysis/Analysis.types";

/** Where one node of the journey stands. */
export type JourneyNodeStatus = "done" | "active" | "pending" | "skipped";

/** One node of the five-step journey the waiting screen walks through. */
export type JourneyNodeView = Readonly<{
  id: "text" | "instructions" | "correction" | "location" | "marking";
  label: string;
  status: JourneyNodeStatus;
  /** Spoken before the label, so a screen reader hears where the node stands. */
  srPrefix: string;
}>;

/** One of the three sections the hub works through in a pass. */
export type SectionPillView = Readonly<{
  section: AnalysisSection;
  label: string;
  status: "done" | "active" | "pending";
  srPrefix: string;
}>;

/** How a category pill reads: untouched, being looked at, already seen, or just spotted. */
type CategoryPillTone = "idle" | "focus" | "seen" | "lit";

/** One editorial category pill of the illustrative layer. */
export type CategoryPillView = Readonly<{
  key: string;
  label: string;
  tone: CategoryPillTone;
}>;

/** The suggestion Word is marking, as the card shows it. */
export type MarkingCardView = Readonly<{
  /** Id of the suggestion, so each new card replays its entrance. */
  id: string;
  category: string;
  /** Says whether the suggestion is a tracked change or a margin comment. */
  kind: string;
  isComment: boolean;
  /** The text the suggestion targets: struck through for a change, highlighted for a comment. */
  anchor: string;
  /** The replacement text; empty for a comment or a deletion. */
  suggestedText: string;
  justification: string;
}>;

/** How the quill moves: it reads, writes, rests while the answer is checked, or marks in Word. */
export type QuillMotion = "reading" | "writing" | "checking" | "resting" | "marking";

/** A line sketched on the page: a guess while the hub writes, a real suggestion while Word marks. */
export type PageMarkView = Readonly<{
  x: number;
  y: number;
  width: number;
  tone: "sketch" | "pending" | "marked";
}>;

/** The "+1 Category" notice floating beside the page. */
export type StageToastView = Readonly<{
  /** Changes with every notice, so a new one replays its entrance. */
  key: number;
  text: string;
}>;

/** What the quill and the page show. */
export type StageView = Readonly<{
  motion: QuillMotion;
  /** 1 while the hub works, smaller while Word marks to leave room for the card. */
  scale: number;
  /** Whether the ink of the writing section runs. */
  ink: boolean;
  /** Whether the reading line band moves. */
  band: boolean;
  /** Whether the checking sweep moves. */
  sweep: boolean;
  marks: readonly PageMarkView[];
  quill: Readonly<{ x: number; y: number }>;
  toast: StageToastView | null;
  /** `marked/total` while Word marks. */
  badge: string | null;
  /** Says the style profile is still learning, once the hub reports it. */
  profileNote: string | null;
}>;

/** The line under the cancel actions, for each step of the cancel flow. */
type CancelHintView = Readonly<{
  /** Under Cancelar itself; `null` when there is nothing to promise. */
  ask: string | null;
  /** Under Seguir esperando / Sí, cancelar. */
  confirm: string;
}>;

/** Everything the waiting screen draws, derived from the state and the clock. */
export type WaitingView = Readonly<{
  headline: string;
  detail: string;
  /** What the single polite live region says: the headline and the section, never counts. */
  announcement: string;
  /** Time since the wait began, as m:ss. */
  elapsed: string;
  /** Name of the document being analysed; `null` when Word gave none. */
  documentTitle: string | null;
  cancelHint: CancelHintView;
  journey: readonly JourneyNodeView[];
  /** How much of the journey track is filled, from 0 to 100. */
  trackPercent: number;
  sections: readonly SectionPillView[] | null;
  categories: readonly CategoryPillView[] | null;
  /** Whether the excerpt of the user's correction instructions is due. */
  showInstructions: boolean;
  card: MarkingCardView | null;
  tally: string | null;
  stage: StageView;
}>;
