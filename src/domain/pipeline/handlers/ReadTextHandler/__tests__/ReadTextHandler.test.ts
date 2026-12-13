import type { DocumentSnapshot } from "../../../../addressing/DocumentSnapshot.types";
import type { IAnalysisPort, IDocumentPort } from "../../../../ports";
import type { PipelineContext } from "../../../PipelineContext";
import { PipelineEventEmitter } from "../../../PipelineEvents";
import { ReadTextHandler } from "../ReadTextHandler";

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Document snapshot fixture the suggestions are addressed against. */
const snapshot: DocumentSnapshot = {
  paragraphs: [{ key: "p0", text: "Hello world", indented: false, pendingChanges: false }],
};

/** Builds a pipeline context fixture, overridable per test. */
function makeContext(overrides: Partial<PipelineContext> = {}): PipelineContext {
  const documentPort: IDocumentPort = {
    getTextToAnalyze: vi.fn(),
    getDocumentUuid: vi.fn(),
    applySuggestions: vi.fn(),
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

  const analysisPort: IAnalysisPort = {
    getReadiness: vi.fn(),
    startAnalysis: vi.fn(),
    getAnalysis: vi.fn(),
    cancelAnalysis: vi.fn(),
  };

  return {
    documentPort,
    analysisPort,
    emitter: new PipelineEventEmitter(),
    genero: "general",
    maxChunkSize: 5000,
    ...overrides,
  };
}

// ---------------------------------------------------------------------------
// Tests
// ---------------------------------------------------------------------------

describe("ReadTextHandler", () => {
  let handler: ReadTextHandler;
  let next: () => Promise<void>;

  beforeEach(() => {
    handler = new ReadTextHandler();
    next = vi.fn<() => Promise<void>>();
  });

  // -----------------------------------------------------------------------
  // Happy path — document text
  // -----------------------------------------------------------------------

  describe("happy path: full document text", () => {
    it("reads text from documentPort and sets ctx.text", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Hello world",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.text).toBe("Hello world");
    });

    it("keeps the document title in ctx.documentTitle", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Hello world",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        documentTitle: "Chapter 3",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.documentTitle).toBe("Chapter 3");
    });

    it("keeps the snapshot the text was derived from in ctx.snapshot", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Hello world",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.snapshot).toBe(snapshot);
    });

    it("leaves ctx.snapshot unset when the text is empty", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot: { paragraphs: [] },
      });

      await handler.handle(ctx, next);

      expect(ctx.snapshot).toBeUndefined();
      expect(ctx.aborted).toBe(true);
    });

    it("sets ctx.isSelection to false when reading full document", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Some document text",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.isSelection).toBe(false);
    });

    it("calls next() after successfully reading text", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(next).toHaveBeenCalledOnce();
    });

    it("does not set aborted on success", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.aborted).toBeUndefined();
      expect(ctx.abortReason).toBeUndefined();
    });
  });

  // -----------------------------------------------------------------------
  // Happy path — selection text
  // -----------------------------------------------------------------------

  describe("happy path: selection text", () => {
    it("sets ctx.isSelection to true when text comes from a selection", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Selected text",
        isSelection: true,
        documentUuid: "doc-uuid-selection",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.isSelection).toBe(true);
      expect(ctx.text).toBe("Selected text");
      expect(ctx.documentUuid).toBe("doc-uuid-selection");
    });

    it("calls next() for selection text", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Selected",
        isSelection: true,
        documentUuid: "doc-uuid-selection",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(next).toHaveBeenCalledOnce();
    });
  });

  // -----------------------------------------------------------------------
  // Emitter events
  // -----------------------------------------------------------------------

  describe("emitter events", () => {
    it("emits phaseStart('reading') at the beginning", async () => {
      const emitter = new PipelineEventEmitter();
      const onPhaseStart = vi.fn();
      emitter.subscribe({ onPhaseStart });

      const ctx = makeContext({ emitter });
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(onPhaseStart).toHaveBeenCalledWith("reading", "Leyendo texto...");
    });

    it("emits the document title when Word gave one, and nothing when it did not", async () => {
      const emitter = new PipelineEventEmitter();
      const onDocumentTitle = vi.fn();
      emitter.subscribe({ onDocumentTitle });
      const ctx = makeContext({ emitter });
      const read = vi.mocked(ctx.documentPort.getTextToAnalyze);
      read.mockResolvedValueOnce({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        documentTitle: "Chapter 3",
        snapshot,
      });

      await handler.handle(ctx, next);
      expect(onDocumentTitle).toHaveBeenCalledExactlyOnceWith("Chapter 3");

      onDocumentTitle.mockClear();
      read.mockResolvedValueOnce({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });
      await handler.handle(ctx, next);
      expect(onDocumentTitle).not.toHaveBeenCalled();
    });

    it("emits phaseComplete('reading') on success", async () => {
      const emitter = new PipelineEventEmitter();
      const onPhaseComplete = vi.fn();
      emitter.subscribe({ onPhaseComplete });

      const ctx = makeContext({ emitter });
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(onPhaseComplete).toHaveBeenCalledWith("reading");
    });

    it("emits phaseStart but NOT phaseComplete when text is empty", async () => {
      const emitter = new PipelineEventEmitter();
      const onPhaseStart = vi.fn();
      const onPhaseComplete = vi.fn();
      emitter.subscribe({ onPhaseStart, onPhaseComplete });

      const ctx = makeContext({ emitter });
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "",
        isSelection: false,
        documentUuid: "doc-uuid-empty",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(onPhaseStart).toHaveBeenCalledOnce();
      expect(onPhaseComplete).not.toHaveBeenCalled();
    });

    it("emits abort with reason when text is empty", async () => {
      const emitter = new PipelineEventEmitter();
      const onAbort = vi.fn();
      emitter.subscribe({ onAbort });

      const ctx = makeContext({ emitter });
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "",
        isSelection: false,
        documentUuid: "doc-uuid-empty",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(onAbort).toHaveBeenCalledWith("El documento está vacío. Escribe algo primero.");
    });
  });

  // -----------------------------------------------------------------------
  // Abort — empty text
  // -----------------------------------------------------------------------

  describe("abort: empty text", () => {
    it("aborts when text is an empty string", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "",
        isSelection: false,
        documentUuid: "doc-uuid-empty",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.aborted).toBe(true);
      expect(ctx.abortReason).toBe("El documento está vacío. Escribe algo primero.");
      expect(next).not.toHaveBeenCalled();
    });

    it("aborts when text is only whitespace", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "   \n\t  ",
        isSelection: false,
        documentUuid: "doc-uuid-empty",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.aborted).toBe(true);
      expect(next).not.toHaveBeenCalled();
    });

    it("does not set ctx.text when aborting on empty text", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "",
        isSelection: false,
        documentUuid: "doc-uuid-empty",
        snapshot,
      });

      await handler.handle(ctx, next);

      // The handler returns before setting ctx.text in the abort path
      expect(ctx.text).toBeUndefined();
    });
  });

  // -----------------------------------------------------------------------
  // Edge cases
  // -----------------------------------------------------------------------

  describe("edge cases", () => {
    it("handles text with only a single character", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "a",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.text).toBe("a");
      expect(ctx.aborted).toBeUndefined();
      expect(next).toHaveBeenCalledOnce();
    });

    it("propagates errors thrown by documentPort.getTextToAnalyze", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockRejectedValue(new Error("Office.js error"));

      await expect(handler.handle(ctx, next)).rejects.toThrow("Office.js error");
      expect(next).not.toHaveBeenCalled();
    });

    it("calls documentPort.getTextToAnalyze exactly once", async () => {
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: "Content",
        isSelection: false,
        documentUuid: "doc-uuid-1",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.documentPort.getTextToAnalyze).toHaveBeenCalledOnce();
    });

    it("handles very large text without issue", async () => {
      const largeText = "x".repeat(500_000);
      const ctx = makeContext();
      vi.mocked(ctx.documentPort.getTextToAnalyze).mockResolvedValue({
        text: largeText,
        isSelection: false,
        documentUuid: "doc-uuid-large",
        snapshot,
      });

      await handler.handle(ctx, next);

      expect(ctx.text).toBe(largeText);
      expect(ctx.text?.length).toBe(500_000);
      expect(next).toHaveBeenCalledOnce();
    });
  });
});
