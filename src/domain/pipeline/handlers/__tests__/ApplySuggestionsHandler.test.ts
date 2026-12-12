import type { DocumentSnapshot } from "../../../addressing/DocumentSnapshot.types";
import type { IAnalysisPort, IDocumentPort, IApplyFailureDiagnosticsPort } from "../../../ports";
import type { ApplySuggestionsResult } from "../../../DocumentApplication.types";
import type { Suggestion } from "../../../suggestion/Suggestion.types";
import type { ProgressCallback } from "../../PipelineEvents";
import type { PipelineContext } from "../../PipelineContext";
import { PipelineEventEmitter } from "../../PipelineEvents";
import { ApplySuggestionsHandler } from "../ApplySuggestionsHandler";

// ---------------------------------------------------------------------------
// Factories
// ---------------------------------------------------------------------------

/** Builds a suggestion fixture, overridable per test. */
function makeSuggestion(overrides: Partial<Suggestion> = {}): Suggestion {
  const anchor = overrides.anchor ?? "texto original";
  return {
    id: "s1",
    context: overrides.context ?? `Contexto con ${anchor}.`,
    anchor,
    suggestedText: "texto mejorado",
    justification: "Mejora de estilo",
    category: "Redundancia",
    severity: "medium",
    type: "track-change",
    ...overrides,
  };
}

/** Builds the apply result of a single insertion. */
function makeInsertionResult(
  overrides: Partial<ApplySuggestionsResult> = {}
): ApplySuggestionsResult {
  return {
    successCount: 1,
    failedSuggestions: [],
    pendingAfter: {
      pendingStylisticArtifacts: 1,
      hasPendingStylisticArtifacts: true,
      trackChangesActive: true,
    },
    documentState: "pending-review",
    trackChangesActivatedForBatch: false,
    pendingComments: [],
    ...overrides,
  };
}

/** Builds a document port mock whose apply call resolves to the given result. */
function makeMockDocumentPort(
  result: ApplySuggestionsResult = makeInsertionResult()
): IDocumentPort {
  return {
    getTextToAnalyze: vi.fn(),
    getDocumentUuid: vi.fn(),
    applySuggestions: vi.fn().mockResolvedValue(result),
    insertPendingComments: vi.fn().mockResolvedValue(undefined),
    getCleanupPreview: vi.fn(),
    cleanupResolvedComments: vi.fn(),
    acceptSuggestion: vi.fn(),
    rejectSuggestion: vi.fn(),
    getDocumentReviewState: vi.fn(),
    disableTrackChanges: vi.fn(),
    navigateToText: vi.fn(),
    subscribeSelectionChanges: vi.fn(() => () => {}),
  };
}

/** Builds an analysis port mock with every operation stubbed. */
function makeMockAnalysisPort(): IAnalysisPort {
  return {
    getReadiness: vi.fn(),
    startAnalysis: vi.fn(),
    getAnalysis: vi.fn(),
    cancelAnalysis: vi.fn(),
  };
}

/** One paragraph that holds every suggestion `makeSuggestion` builds by default. */
const PARAGRAPH_TEXT = "Contexto con texto original.";

/** Builds a document snapshot with one paragraph per given text. */
function makeSnapshot(...texts: string[]): DocumentSnapshot {
  return {
    paragraphs: texts.map((text, index) => ({
      key: `p${index}`,
      text,
      indented: false,
      pendingChanges: false,
    })),
  };
}

/** Builds a pipeline context wired to port mocks, overridable per test. */
function makePipelineContext(
  rawSuggestions: Suggestion[] | undefined,
  documentPort?: IDocumentPort,
  overrides: Partial<PipelineContext> = {}
): PipelineContext {
  return {
    documentPort: documentPort ?? makeMockDocumentPort(),
    analysisPort: makeMockAnalysisPort(),
    emitter: new PipelineEventEmitter(),
    genero: "general",
    maxChunkSize: 100_000,
    rawSuggestions,
    snapshot: makeSnapshot(PARAGRAPH_TEXT),
    chunkErrors: [],
    isSelection: false,
    ...overrides,
  };
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe("ApplySuggestionsHandler", () => {
  let handler: ApplySuggestionsHandler;
  let next: () => Promise<void>;
  let reportApplyFailure: ReturnType<
    typeof vi.fn<IApplyFailureDiagnosticsPort["reportApplyFailure"]>
  >;

  beforeEach(() => {
    reportApplyFailure = vi
      .fn<IApplyFailureDiagnosticsPort["reportApplyFailure"]>()
      .mockResolvedValue(undefined);
    const diagnostics: IApplyFailureDiagnosticsPort = { reportApplyFailure };
    handler = new ApplySuggestionsHandler(diagnostics);
    next = vi.fn<() => Promise<void>>();
  });

  describe("required context", () => {
    it("throws when the context has no raw suggestions", async () => {
      const docPort = makeMockDocumentPort();
      const ctx = makePipelineContext(undefined, docPort);

      await expect(handler.handle(ctx, next)).rejects.toThrow(
        "ApplySuggestionsHandler requires ctx.rawSuggestions and ctx.snapshot."
      );

      expect(docPort.applySuggestions).not.toHaveBeenCalled();
      expect(next).not.toHaveBeenCalled();
    });

    it("throws when the context has no snapshot", async () => {
      const docPort = makeMockDocumentPort();
      const ctx = makePipelineContext([makeSuggestion()], docPort, { snapshot: undefined });

      await expect(handler.handle(ctx, next)).rejects.toThrow(
        "ApplySuggestionsHandler requires ctx.rawSuggestions and ctx.snapshot."
      );

      expect(docPort.applySuggestions).not.toHaveBeenCalled();
      expect(next).not.toHaveBeenCalled();
    });
  });

  describe("addressing before applying", () => {
    it("hands the document only the addressed suggestions, with the snapshot and a progress callback", async () => {
      const addressable = makeSuggestion({ id: "s1", anchor: "texto original" });
      const refused = makeSuggestion({ id: "s2", context: "no está", anchor: "no" });
      const snapshot = makeSnapshot(PARAGRAPH_TEXT);
      const docPort = makeMockDocumentPort();
      const ctx = makePipelineContext([addressable, refused], docPort, { snapshot });

      await handler.handle(ctx, next);

      expect(docPort.applySuggestions).toHaveBeenCalledExactlyOnceWith(
        [
          {
            suggestion: addressable,
            address: { paragraphKey: "p0", offset: 13, length: 14 },
            targetText: "texto original",
          },
        ],
        snapshot,
        expect.any(Function),
        expect.any(Function)
      );
    });

    it("stores in ctx.result the refusals first and then the document failures, with the rest of the port result", async () => {
      const refused = makeSuggestion({ id: "refused", context: "no está", anchor: "no" });
      const failedByDocument = makeSuggestion({ id: "failed", anchor: "texto original" });
      const documentFailure = {
        suggestion: failedByDocument,
        reason: "paragraph-changed" as const,
        message: "El párrafo cambió. Vuelve a analizarlo.",
      };
      const portResult = makeInsertionResult({
        successCount: 0,
        failedSuggestions: [documentFailure],
        trackChangesActivatedForBatch: true,
      });
      const ctx = makePipelineContext(
        [refused, failedByDocument],
        makeMockDocumentPort(portResult)
      );

      await handler.handle(ctx, next);

      expect(ctx.result).toEqual({
        ...portResult,
        failedSuggestions: [
          expect.objectContaining({ suggestion: refused, reason: "not-found" }),
          documentFailure,
        ],
      });
    });

    it("never sets ctx.aborted and always calls next()", async () => {
      const ctx = makePipelineContext([makeSuggestion()]);

      await handler.handle(ctx, next);

      expect(ctx.aborted).toBeUndefined();
      expect(next).toHaveBeenCalledOnce();
    });
  });

  describe("event emission", () => {
    it("emits the start of the applying phase before the document is touched", async () => {
      const emitter = new PipelineEventEmitter();
      const events: string[] = [];
      emitter.subscribe({
        onPhaseStart: (phase, message) => events.push(`start:${phase}:${message}`),
      });
      const docPort = makeMockDocumentPort();
      vi.mocked(docPort.applySuggestions).mockImplementation(async () => {
        events.push("apply");
        return makeInsertionResult();
      });
      const ctx = makePipelineContext([makeSuggestion()], docPort, { emitter });

      await handler.handle(ctx, next);

      expect(events).toEqual(["start:applying:Marcando sugerencias en el documento...", "apply"]);
    });

    it("emits a marking event for each suggestion the document reports it is about to write", async () => {
      const emitter = new PipelineEventEmitter();
      const onSuggestionMarking = vi.fn();
      emitter.subscribe({ onSuggestionMarking });
      const marked = makeSuggestion({ id: "s1" });
      const docPort = makeMockDocumentPort();
      vi.mocked(docPort.applySuggestions).mockImplementation(
        async (_targets, _snapshot, _onProgress, onMarking) => {
          onMarking?.({ suggestion: marked, position: 1, total: 2 });
          return makeInsertionResult();
        }
      );
      const ctx = makePipelineContext([marked], docPort, { emitter });

      await handler.handle(ctx, next);

      expect(onSuggestionMarking).toHaveBeenCalledExactlyOnceWith({
        suggestion: marked,
        position: 1,
        total: 2,
      });
    });

    it("keeps forwarding the per-suggestion progress of the document as progress events", async () => {
      const emitter = new PipelineEventEmitter();
      const onProgress = vi.fn();
      emitter.subscribe({ onProgress });
      const docPort = makeMockDocumentPort();
      vi.mocked(docPort.applySuggestions).mockImplementation(
        async (_targets, _snapshot, report) => {
          report?.("applying", 1, 1, "Aplicando sugerencia 1 de 1...");
          return makeInsertionResult();
        }
      );
      const ctx = makePipelineContext([makeSuggestion()], docPort, { emitter });

      await handler.handle(ctx, next);

      expect(onProgress).toHaveBeenCalledExactlyOnceWith(1, 1, "Aplicando sugerencia 1 de 1...");
    });

    it("emits phaseComplete with 'applying'", async () => {
      const emitter = new PipelineEventEmitter();
      const emitPhaseComplete = vi.spyOn(emitter, "emitPhaseComplete");
      const ctx = makePipelineContext([makeSuggestion()], undefined, { emitter });

      await handler.handle(ctx, next);

      expect(emitPhaseComplete).toHaveBeenCalledWith("applying");
    });

    it("emits complete with every raw suggestion, refused ones included, the result, the chunk errors and isSelection", async () => {
      const emitter = new PipelineEventEmitter();
      const emitComplete = vi.spyOn(emitter, "emitComplete");
      const applied = makeSuggestion({ id: "s1" });
      const refused = makeSuggestion({ id: "s2", context: "no está", anchor: "no" });
      const chunkErrors = ["chunk 2 failed"];
      const ctx = makePipelineContext([applied, refused], undefined, {
        emitter,
        chunkErrors,
        isSelection: true,
      });

      await handler.handle(ctx, next);

      expect(emitComplete).toHaveBeenCalledExactlyOnceWith(
        [applied, refused],
        ctx.result,
        chunkErrors,
        true
      );
    });

    it("emits an empty chunk error list when the context has none", async () => {
      const emitter = new PipelineEventEmitter();
      const emitComplete = vi.spyOn(emitter, "emitComplete");
      const ctx = makePipelineContext([makeSuggestion()], undefined, {
        emitter,
        chunkErrors: undefined,
      });

      await handler.handle(ctx, next);

      expect(emitComplete).toHaveBeenCalledWith(expect.any(Array), expect.any(Object), [], false);
    });

    it("emits isSelection as false when the context does not say", async () => {
      const emitter = new PipelineEventEmitter();
      const emitComplete = vi.spyOn(emitter, "emitComplete");
      const ctx = makePipelineContext([makeSuggestion()], undefined, {
        emitter,
        isSelection: undefined,
      });

      await handler.handle(ctx, next);

      expect(emitComplete).toHaveBeenCalledWith(expect.any(Array), expect.any(Object), [], false);
    });
  });

  describe("progress bridge", () => {
    it("forwards the document's progress to emitter.emitProgress", async () => {
      const emitter = new PipelineEventEmitter();
      const emitProgress = vi.spyOn(emitter, "emitProgress");
      const docPort = makeMockDocumentPort();
      vi.mocked(docPort.applySuggestions).mockImplementation(
        async (_targets, _snapshot, onProgress?: ProgressCallback) => {
          onProgress?.("applying", 1, 2, "Aplicando sugerencia 1 de 2...");
          onProgress?.("applying", 2, 2, "Aplicando sugerencia 2 de 2...");
          return makeInsertionResult({ successCount: 2 });
        }
      );
      const ctx = makePipelineContext([makeSuggestion()], docPort, { emitter });

      await handler.handle(ctx, next);

      expect(emitProgress).toHaveBeenCalledTimes(2);
      expect(emitProgress).toHaveBeenNthCalledWith(1, 1, 2, "Aplicando sugerencia 1 de 2...");
      expect(emitProgress).toHaveBeenNthCalledWith(2, 2, 2, "Aplicando sugerencia 2 de 2...");
    });
  });

  describe("apply failure diagnostics", () => {
    const documentUuid = "8f14e45f-ceea-467a-a866-051b5c2b1b1a";

    it("reports the failures of the document with their stage", async () => {
      const stale = makeSuggestion({
        id: "0123456789abcdef",
        context: PARAGRAPH_TEXT,
        anchor: "Contexto",
      });
      const unknownStage = makeSuggestion({
        id: "fedcba9876543210",
        context: PARAGRAPH_TEXT,
        anchor: "con",
      });
      const covered = makeSuggestion({
        id: "aaaaaaaaaaaaaaaa",
        context: PARAGRAPH_TEXT,
        anchor: "original",
      });
      const result = makeInsertionResult({
        successCount: 0,
        failedSuggestions: [
          {
            suggestion: stale,
            reason: "not-found",
            message: "Anchor no encontrado en el contexto",
            locateFailure: { stage: "context" },
            appliedBefore: ["1111111111111111"],
          },
          {
            suggestion: unknownStage,
            reason: "paragraph-changed",
            message: "El párrafo cambió. Vuelve a analizarlo.",
          },
          { suggestion: covered, reason: "covered-by-existing-cc", message: "CC existente" },
        ],
      });
      const ctx = makePipelineContext(
        [stale, unknownStage, covered],
        makeMockDocumentPort(result),
        { documentUuid }
      );

      await handler.handle(ctx, next);

      expect(reportApplyFailure.mock.calls).toEqual([
        [
          expect.objectContaining({
            suggestionId: "0123456789abcdef",
            documentId: documentUuid,
            reason: "not-found",
            stage: "context",
            appliedBefore: ["1111111111111111"],
          }),
        ],
        [
          {
            suggestionId: "fedcba9876543210",
            documentId: documentUuid,
            reason: "not-found",
            stage: "unknown",
            message: "El párrafo cambió. Vuelve a analizarlo.",
          },
        ],
        [
          {
            suggestionId: "aaaaaaaaaaaaaaaa",
            documentId: documentUuid,
            reason: "covered-by-existing-cc",
            stage: "unknown",
            message: "CC existente",
          },
        ],
      ]);
    });

    it("reports the suggestions addressing refused, as the hub's contract takes them", async () => {
      const missing = makeSuggestion({ id: "missing", context: "no está", anchor: "no" });
      const twice = makeSuggestion({ id: "twice", context: "Hola", anchor: "Hola" });
      const first = makeSuggestion({ id: "first", context: "Hola mundo", anchor: "mundo" });
      const overlapping = makeSuggestion({ id: "overlap", context: "Hola mundo", anchor: "mundo" });
      const ctx = makePipelineContext(
        [missing, twice, first, overlapping],
        makeMockDocumentPort(makeInsertionResult({ successCount: 1 })),
        { documentUuid, snapshot: makeSnapshot("Hola mundo", "Hola otra vez") }
      );

      await handler.handle(ctx, next);

      expect(reportApplyFailure.mock.calls).toEqual([
        [
          expect.objectContaining({
            suggestionId: "missing",
            documentId: documentUuid,
            reason: "not-found",
            stage: "context",
          }),
        ],
        [
          expect.objectContaining({
            suggestionId: "twice",
            documentId: documentUuid,
            reason: "not-found",
            stage: "unknown",
            message: "El texto aparece varias veces en el párrafo.",
          }),
        ],
      ]);
    });

    it("does not wait for the report before completing", async () => {
      reportApplyFailure.mockReturnValue(new Promise(() => {}));
      const stale = makeSuggestion({ id: "0123456789abcdef" });
      const result = makeInsertionResult({
        successCount: 0,
        failedSuggestions: [
          { suggestion: stale, reason: "not-found", message: "Anchor no encontrado" },
        ],
      });
      const ctx = makePipelineContext([stale], makeMockDocumentPort(result), { documentUuid });

      await handler.handle(ctx, next);

      expect(next).toHaveBeenCalledOnce();
    });

    it("skips reporting when the document has no id", async () => {
      const stale = makeSuggestion({ id: "0123456789abcdef" });
      const result = makeInsertionResult({
        successCount: 0,
        failedSuggestions: [
          { suggestion: stale, reason: "not-found", message: "Anchor no encontrado" },
        ],
      });
      const ctx = makePipelineContext([stale], makeMockDocumentPort(result));

      await handler.handle(ctx, next);

      expect(reportApplyFailure).not.toHaveBeenCalled();
    });
  });
});
