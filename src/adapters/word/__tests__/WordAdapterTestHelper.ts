import type { AddressedSuggestion } from "../../../domain/addressing/DocumentSnapshot.types";
import type { Suggestion } from "../../../domain/suggestion/Suggestion.types";
import type { ApplySuggestionCommandResult } from "../ApplySuggestionCommand.types";
import type {
  FakeDocumentOptions,
  FakeDocumentParagraph,
  WordRunCallback,
} from "./WordAdapterTestHelper.types";

const hoistedCommandMocks = vi.hoisted(() => ({
  constructor: vi.fn<(target: AddressedSuggestion) => void>(),
  applyAt:
    vi.fn<(target: AddressedSuggestion, range: unknown) => Promise<ApplySuggestionCommandResult>>(),
}));

const hoistedCleanupMocks = vi.hoisted(() => ({
  getCleanupPreview: vi.fn(),
  cleanupResolvedComments: vi.fn(),
}));

/**
 * Returns the shared command mock registry used by WordAdapter tests.
 */
export function getCommandMocks() {
  return hoistedCommandMocks;
}

/**
 * Returns the shared cleanup mock registry used by WordAdapter tests.
 */
export function getCleanupMocks() {
  return hoistedCleanupMocks;
}

vi.mock("../ApplySuggestionCommand", () => ({
  ApplySuggestionCommand: class {
    private readonly target: AddressedSuggestion;

    constructor(target: AddressedSuggestion) {
      this.target = target;
      hoistedCommandMocks.constructor(target);
    }

    applyAt(_context: unknown, range: unknown) {
      return hoistedCommandMocks.applyAt(this.target, range);
    }
  },
}));

vi.mock("../cleanup/CommentCleanup", () => ({
  getCleanupPreview: hoistedCleanupMocks.getCleanupPreview,
  cleanupResolvedComments: hoistedCleanupMocks.cleanupResolvedComments,
  OVERLAPPING_RELATIONS: [
    "Equal",
    "Contains",
    "ContainsStart",
    "ContainsEnd",
    "Inside",
    "InsideStart",
    "InsideEnd",
    "OverlapsBefore",
    "OverlapsAfter",
  ],
  STYLISTIC_TAG_PREFIX: "stylistic:",
}));

/**
 * Builds a canonical suggestion fixture for `WordAdapter` tests.
 */
export function makeSuggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  const anchor = overrides.anchor ?? "texto original";
  return {
    id: "s-1",
    context: overrides.context ?? `Contexto con ${anchor}.`,
    anchor,
    suggestedText: "texto sugerido",
    justification: "Mas claro",
    category: "Claridad",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/**
 * Installs a `Word.run` mock that resolves against the provided context.
 */
export function installWordWithContext(context: any) {
  const run = vi.fn(async <T>(callback: WordRunCallback<T>) => callback(context));
  const wordGlobal = globalThis as unknown as {
    Word?: {
      run: typeof run;
      ChangeTrackingMode: Record<string, string>;
    };
  };
  wordGlobal.Word = {
    run,
    ChangeTrackingMode: {
      off: "off",
      trackAll: "trackAll",
      trackMine: "trackMine",
    },
  };
  return run;
}

/**
 * Installs a rejecting `Word.run` mock for adapter sad paths.
 */
export function installRejectingWord(error: Error) {
  const run = vi.fn().mockRejectedValue(error);
  const wordGlobal = globalThis as unknown as {
    Word?: { run: typeof run };
  };
  wordGlobal.Word = { run };
  return run;
}

/**
 * Installs an `Office.context.document.settings` mock for document identity tests.
 */
export function installOfficeDocumentSettings(
  options: {
    existingValue?: unknown;
    saveErrorMessage?: string;
  } = {}
) {
  const get = vi.fn((_key: string) => options.existingValue);
  const set = vi.fn();
  const saveAsync = vi.fn((callback: (result: Office.AsyncResult<void>) => void) => {
    if (options.saveErrorMessage) {
      callback({
        status: "failed" as unknown as Office.AsyncResultStatus,
        error: { message: options.saveErrorMessage } as Office.Error,
      } as Office.AsyncResult<void>);
      return;
    }

    callback({
      status: "succeeded" as unknown as Office.AsyncResultStatus,
      value: undefined,
    } as Office.AsyncResult<void>);
  });

  const settings = { get, set, saveAsync } as unknown as Office.Settings;
  const officeGlobal = globalThis as unknown as {
    Office?: {
      AsyncResultStatus?: Record<string, string>;
      context?: {
        document?: {
          settings?: Office.Settings;
        };
      };
    };
  };

  const existingAsyncResultStatus = officeGlobal.Office?.AsyncResultStatus;

  officeGlobal.Office = {
    AsyncResultStatus: existingAsyncResultStatus
      ? {
          Succeeded: "succeeded",
          Failed: "failed",
          ...existingAsyncResultStatus,
        }
      : {
          Succeeded: "succeeded",
          Failed: "failed",
        },
    context: {
      document: {
        settings,
      },
    },
  };

  return { settings, get, set, saveAsync };
}

/**
 * Builds the fake Word context the text source reads: the selection, the body
 * and, for paragraphs that have a reviewed reading, the tracked changes that
 * say which paragraphs have pending changes. Every handle the adapter calls is
 * a spy, so a test can tell which scope it loaded and read.
 */
export function createFakeDocument(options: FakeDocumentOptions) {
  const selection = {
    load: vi.fn(),
    text: options.selection?.text ?? "",
    paragraphs: createParagraphCollection(options.selection?.paragraphs ?? []),
  };
  const body = { paragraphs: createParagraphCollection(options.body) };
  const context = {
    document: { getSelection: vi.fn(() => selection), body },
    sync: vi.fn().mockResolvedValue(undefined),
  };
  return { context, selection, body };
}

function createParagraphCollection(paragraphs: FakeDocumentParagraph[]) {
  const changes = {
    load: vi.fn(),
    items: paragraphs
      .filter((paragraph) => paragraph.reviewedReading !== undefined)
      .map((paragraph) => ({
        getRange: () => ({
          paragraphs: { load: vi.fn(), items: [{ uniqueLocalId: paragraph.key }] },
        }),
      })),
  };
  const expanded = { getTrackedChanges: vi.fn(() => changes) };
  const items = paragraphs.map((paragraph) => {
    const whole = { expandTo: vi.fn(() => expanded) };
    return {
      uniqueLocalId: paragraph.key,
      text: paragraph.text,
      styleBuiltIn: paragraph.styleBuiltIn ?? "Normal",
      firstLineIndent: paragraph.firstLineIndent ?? 0,
      leftIndent: paragraph.leftIndent ?? 0,
      getReviewedText: vi.fn(() => ({ value: paragraph.reviewedReading })),
      getRange: vi.fn(() => whole),
      whole,
    };
  });

  return {
    items,
    load: vi.fn(),
    getFirst: vi.fn(() => items[0]),
    getLast: vi.fn(() => items[items.length - 1]),
    expanded,
  };
}
