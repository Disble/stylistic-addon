import { vi } from "vitest";
import type { Suggestion } from "../../../../../domain/suggestion/Suggestion.types";
import { ApplySuggestionIdentityBuilder } from "../../../apply-suggestion/ApplySuggestionIdentityBuilder";
import type {
  ApplyEnvironment,
  ApplyEnvironmentOptions,
  MockControl,
  MockParentControl,
  MockRange,
  MockWrapper,
} from "./ApplySuggestionCommandTestHelper.types";

/** Builder used by the fakes to produce operational wrapper identities. */
const identityBuilder = new ApplySuggestionIdentityBuilder();

/** Builds a default suggestion fixture for apply-suggestion command tests. */
export function makeSuggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  const anchor = overrides.anchor ?? "texto original";
  return {
    id: "s1",
    context: overrides.context ?? `Contexto con ${anchor}.`,
    anchor,
    suggestedText: "texto sugerido",
    justification: "Mejora la claridad",
    category: "Estilo",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** The title Word stores on the operational wrapper the command creates for a suggestion. */
export function operationalWrapperTitle(suggestion: Suggestion): string {
  return identityBuilder.serializeReplaceIdentity(identityBuilder.buildReplaceIdentity(suggestion));
}

/** The tag of the operational wrapper the command creates for a suggestion. */
export function operationalWrapperTag(suggestion: Suggestion): string {
  return identityBuilder.buildOperationalWrapperTag(suggestion);
}

/** Creates a fake content control with the surface the apply command touches. */
function createControl(): MockControl {
  return { tag: "", title: "", appearance: "", cannotDelete: true };
}

/** Creates a fake range that tracks its text and the controls inserted around it. */
function createRange(text: string, parent?: MockParentControl): MockRange {
  return {
    text,
    font: { italic: false, bold: false },
    load: vi.fn(),
    insertText: vi.fn(),
    insertContentControl: vi.fn(),
    getReviewedText: vi.fn(),
    parentContentControlOrNullObject: parent ?? {
      isNullObject: true,
      tag: "",
      load: vi.fn(),
      delete: vi.fn(),
    },
  };
}

/**
 * Builds a fake Word document around one target range: the control above it
 * (if any), the wrapper Word creates, the range `insertText` returns and the
 * control the annotation is written on. Every call the command makes lands on
 * one of these handles. It stubs the `Word` enums the command reads, so a test
 * must call `vi.unstubAllGlobals()` afterwards.
 */
export function createApplyEnvironment(options: ApplyEnvironmentOptions = {}): ApplyEnvironment {
  const suggestion = options.suggestion ?? makeSuggestion();
  const targetText = options.targetText ?? suggestion.anchor;
  const annotation = createControl();

  const wrapperRange = createRange(targetText);
  wrapperRange.insertContentControl.mockReturnValue(annotation);

  const createdWrapper: MockWrapper = {
    ...createControl(),
    text: options.wrapperText ?? targetText,
    load: vi.fn(),
    delete: vi.fn(),
    getRange: vi.fn(() => wrapperRange),
  };

  const parent: MockParentControl | undefined = options.parent && {
    isNullObject: false,
    tag: options.parent.tag,
    title: options.parent.title ?? "",
    text: options.parent.text ?? options.wrapperText ?? targetText,
    load: vi.fn(),
    delete: vi.fn(),
    getRange: vi.fn(() => wrapperRange),
  };
  const range = createRange(targetText, parent);
  // The first control the command inserts on the target is the wrapper, except
  // for a comment-only suggestion, which has no wrapper and annotates the target.
  if (suggestion.type === "comment-only") {
    range.insertContentControl.mockReturnValue(annotation);
  } else {
    range.insertContentControl.mockReturnValueOnce(createdWrapper).mockReturnValue(annotation);
  }

  const reading = options.insertedReading ?? {
    current: suggestion.suggestedText ?? "",
    original: "",
  };
  const inserted = createRange(reading.current);
  inserted.insertContentControl.mockReturnValue(annotation);
  inserted.getReviewedText.mockImplementation((version: "Current" | "Original") => ({
    value: version === "Current" ? reading.current : reading.original,
  }));
  range.insertText.mockImplementation(() => {
    if (options.insertError) {
      throw options.insertError;
    }
    return inserted;
  });

  vi.stubGlobal("Word", { InsertLocation: { replace: "Replace" } });
  const sync = vi.fn(async () => undefined);
  return {
    context: { sync } as unknown as Word.RequestContext,
    sync,
    target: {
      suggestion,
      address: { paragraphKey: "p1", offset: 0, length: targetText.length },
      targetText,
    },
    range,
    inserted,
    wrapperRange,
    createdWrapper,
    annotation,
  };
}

/** The range of an environment as the type `applyAt` takes. */
export function rangeOf(env: ApplyEnvironment): Word.Range {
  return env.range as unknown as Word.Range;
}
