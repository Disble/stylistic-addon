/* global RequestInit */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { AnalysisRequestError } from "../../../../domain/analysis/AnalysisRequestError";
import type { AnalysisRequest } from "../../../../domain/analysis/Analysis.types";
import { HttpClient } from "../../../../infrastructure/http/HttpClient";
import { HubAnalysisAdapter } from "../HubAnalysisAdapter";

/** Fetch stub shape that records each request the adapter makes. */
type FetchMock = ReturnType<typeof vi.fn> & typeof fetch;

/** Hub API v1 base URL the adapter under test targets. */
const BASE_URL = "https://localhost:3000/api/v1";
/** Document identifier used in every request and route. */
const DOCUMENT_UUID = "11111111-1111-4111-8111-111111111111";

/** Builds a JSON hub response with the given status and body. */
function jsonResponse(status: number, body: unknown): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json" },
  });
}

/** Builds an RFC 9457 problem response like the hub's refusals. */
function problemResponse(status: number, code: string, detail: string): Response {
  return new Response(JSON.stringify({ type: "about:blank", title: code, status, detail, code }), {
    status,
    headers: { "content-type": "application/problem+json" },
  });
}

/** Builds a hub analysis resource, with fields overridable per test. */
function hubAnalysis(overrides: Record<string, unknown> = {}): Record<string, unknown> {
  return {
    id: "8e0f8a52-6c1f-4a7e-9d43-1b6b1f1d2c3a",
    documentId: DOCUMENT_UUID,
    status: "completed",
    chunks: [
      {
        id: "0",
        status: "completed",
        dropped: 1,
        suggestions: [
          {
            id: "0123456789abcdef",
            context: "Era una vez un texto.",
            anchor: "texto",
            justification: "Más preciso.",
            category: "lexico",
            severity: "low",
            type: "track-change",
            suggestedText: "relato",
          },
          {
            id: "fedcba9876543210",
            context: "Era una vez un texto.",
            anchor: "Era una vez",
            justification: "Fórmula gastada.",
            category: "estilo",
            severity: "medium",
            type: "comment-only",
          },
        ],
      },
      {
        id: "1",
        status: "failed",
        dropped: 0,
        suggestions: [],
        error: "The model request failed: 400 MissingSessionID",
      },
    ],
    profile: "pending",
    createdAt: "2026-10-17T19:54:00.000Z",
    ...overrides,
  };
}

/** Builds a one-chunk analysis request for the test document. */
function makeRequest(): AnalysisRequest {
  return {
    documentUuid: DOCUMENT_UUID,
    genre: "narrativa-literaria",
    chunks: [
      { text: "Era una vez un texto.", index: 0, total: 2, startOffset: 0 },
      { text: "Segundo fragmento.", index: 1, total: 2, startOffset: 23 },
    ],
  };
}

describe("HubAnalysisAdapter", () => {
  let fetchImpl: FetchMock;
  let adapter: HubAnalysisAdapter;

  beforeEach(() => {
    fetchImpl = vi.fn() as unknown as FetchMock;
    adapter = new HubAnalysisAdapter(
      new HttpClient({ baseUrl: BASE_URL, fetchImpl, getAuthToken: () => "hub-token" })
    );
    vi.spyOn(console, "log").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  function lastCall(): { url: string; init: RequestInit } {
    const [url, init] = fetchImpl.mock.calls[fetchImpl.mock.calls.length - 1] as [
      string,
      RequestInit,
    ];
    return { url, init };
  }

  describe("getReadiness", () => {
    it("reports ready when the hub can analyze", async () => {
      fetchImpl.mockResolvedValueOnce(
        jsonResponse(200, { version: "0.0.1", analysis: { ready: true } })
      );

      await expect(adapter.getReadiness()).resolves.toEqual({ ready: true });
      const { url, init } = lastCall();
      expect(url).toBe(`${BASE_URL}/status`);
      expect(init.method).toBe("GET");
      expect(new Headers(init.headers).get("Authorization")).toBe("Bearer hub-token");
    });

    it("passes on the hub's reason when it cannot analyze", async () => {
      fetchImpl.mockResolvedValueOnce(
        jsonResponse(200, {
          version: "0.0.1",
          analysis: { ready: false, reason: "Choose a provider and a model in the hub." },
        })
      );

      await expect(adapter.getReadiness()).resolves.toEqual({
        ready: false,
        reason: "Choose a provider and a model in the hub.",
      });
    });

    it("reports not ready with the problem detail when the hub refuses", async () => {
      fetchImpl.mockResolvedValueOnce(problemResponse(401, "unauthorized", "Missing token"));

      await expect(adapter.getReadiness()).resolves.toEqual({
        ready: false,
        reason: "No se pudo conectar con el hub: Missing token",
      });
    });

    it("reports not ready when the hub is unreachable", async () => {
      fetchImpl.mockRejectedValueOnce(new TypeError("Failed to fetch"));

      await expect(adapter.getReadiness()).resolves.toEqual({
        ready: false,
        reason: "No se pudo conectar con el hub: Failed to fetch",
      });
    });
  });

  describe("startAnalysis", () => {
    it("posts every chunk with its index as id and maps the hub analysis", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(202, hubAnalysis({ status: "partial" })));

      const snapshot = await adapter.startAnalysis(makeRequest());

      const { url, init } = lastCall();
      expect(url).toBe(`${BASE_URL}/documents/${DOCUMENT_UUID}/analyses`);
      expect(init.method).toBe("POST");
      expect(JSON.parse(init.body as string)).toEqual({
        genre: "narrativa-literaria",
        chunks: [
          { id: "0", text: "Era una vez un texto." },
          { id: "1", text: "Segundo fragmento." },
        ],
      });
      expect(snapshot).toEqual({
        analysisId: "8e0f8a52-6c1f-4a7e-9d43-1b6b1f1d2c3a",
        status: "partial",
        profile: "pending",
        chunks: [
          {
            chunkIndex: 0,
            status: "completed",
            dropped: 1,
            suggestions: [
              {
                id: "0123456789abcdef",
                context: "Era una vez un texto.",
                anchor: "texto",
                justification: "Más preciso.",
                category: "lexico",
                severity: "low",
                type: "track-change",
                suggestedText: "relato",
              },
              {
                id: "fedcba9876543210",
                context: "Era una vez un texto.",
                anchor: "Era una vez",
                justification: "Fórmula gastada.",
                category: "estilo",
                severity: "medium",
                type: "comment-only",
              },
            ],
          },
          {
            chunkIndex: 1,
            status: "failed",
            dropped: 0,
            suggestions: [],
            error: "The model request failed: 400 MissingSessionID",
          },
        ],
      });
    });

    it("sends the document title to a hub that accepts it, after reading the hub's version", async () => {
      fetchImpl
        .mockResolvedValueOnce(jsonResponse(200, { version: "1.3.0", analysis: { ready: true } }))
        .mockResolvedValueOnce(jsonResponse(202, hubAnalysis()));

      await adapter.startAnalysis({ ...makeRequest(), documentTitle: "Chapter 3" });

      const [statusUrl, statusInit] = fetchImpl.mock.calls[0] as [string, RequestInit];
      expect(statusUrl).toBe(`${BASE_URL}/status`);
      expect(statusInit.method).toBe("GET");
      const { url, init } = lastCall();
      expect(url).toBe(`${BASE_URL}/documents/${DOCUMENT_UUID}/analyses`);
      expect(JSON.parse(init.body as string)).toEqual({
        genre: "narrativa-literaria",
        title: "Chapter 3",
        chunks: [
          { id: "0", text: "Era una vez un texto." },
          { id: "1", text: "Segundo fragmento." },
        ],
      });
    });

    it.each([
      ["1.3.0", true],
      ["1.3.1", true],
      ["1.10.0", true],
      ["2.0.0", true],
      ["1.2.1", false],
      ["1.3.0-beta.1", false],
      ["0.9.9", false],
      ["dev", false],
    ])("with a %s hub sends the title: %s", async (version, sendsTitle) => {
      fetchImpl
        .mockResolvedValueOnce(jsonResponse(200, { version, analysis: { ready: true } }))
        .mockResolvedValueOnce(jsonResponse(202, hubAnalysis()));

      await adapter.startAnalysis({ ...makeRequest(), documentTitle: "Chapter 3" });

      const body = JSON.parse(lastCall().init.body as string) as Record<string, unknown>;
      expect("title" in body).toBe(sendsTitle);
    });

    it("leaves the title out and still starts the analysis when the hub's version cannot be read", async () => {
      fetchImpl
        .mockResolvedValueOnce(problemResponse(500, "internal", "Status unavailable"))
        .mockResolvedValueOnce(jsonResponse(202, hubAnalysis({ status: "running" })));

      const snapshot = await adapter.startAnalysis({
        ...makeRequest(),
        documentTitle: "Chapter 3",
      });

      const body = JSON.parse(lastCall().init.body as string) as Record<string, unknown>;
      expect(body).not.toHaveProperty("title");
      expect(snapshot.status).toBe("running");
    });

    it("maps the live progress and the profile status the hub reports", async () => {
      fetchImpl.mockResolvedValueOnce(
        jsonResponse(
          200,
          hubAnalysis({
            status: "running",
            progress: { pass: "correction", section: "writing" },
            profile: "updated",
          })
        )
      );

      const snapshot = await adapter.getAnalysis("a1");

      expect(snapshot.progress).toEqual({ pass: "correction", section: "writing" });
      expect(snapshot.profile).toBe("updated");
    });

    it("keeps a null progress as null, since no part is running", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, hubAnalysis({ progress: null })));

      const snapshot = await adapter.getAnalysis("a1");

      expect(snapshot.progress).toBeNull();
    });

    it("leaves progress and profile out when an older hub does not report them", async () => {
      const { profile: _profile, ...older } = hubAnalysis();
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, older));

      const snapshot = await adapter.getAnalysis("a1");

      expect(snapshot).not.toHaveProperty("progress");
      expect(snapshot).not.toHaveProperty("profile");
    });

    it.each([
      ["a pass it does not know", { pass: "polish", section: "writing" }],
      ["a section it does not know", { pass: "correction", section: "dreaming" }],
      ["a value that is not an object", "writing"],
      ["an object without a section", { pass: "correction" }],
    ])("drops a progress with %s", async (_label, progress) => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, hubAnalysis({ progress })));

      const snapshot = await adapter.getAnalysis("a1");

      expect(snapshot).not.toHaveProperty("progress");
    });

    it("drops a profile status it does not know", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, hubAnalysis({ profile: "exploded" })));

      const snapshot = await adapter.getAnalysis("a1");

      expect(snapshot).not.toHaveProperty("profile");
    });

    it("cuts a title longer than the hub accepts to its first 255 characters", async () => {
      fetchImpl
        .mockResolvedValueOnce(jsonResponse(200, { version: "1.3.0", analysis: { ready: true } }))
        .mockResolvedValueOnce(jsonResponse(202, hubAnalysis()));

      await adapter.startAnalysis({ ...makeRequest(), documentTitle: "a".repeat(300) });

      const body = JSON.parse(lastCall().init.body as string) as Record<string, unknown>;
      expect(body.title).toBe("a".repeat(255));
    });

    it("does not read the hub's version when the document has no title", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(202, hubAnalysis()));

      await adapter.startAnalysis(makeRequest());

      expect(fetchImpl).toHaveBeenCalledOnce();
      expect(JSON.parse(lastCall().init.body as string)).not.toHaveProperty("title");
    });

    it("throws the problem detail and status when the hub refuses", async () => {
      fetchImpl.mockResolvedValueOnce(
        problemResponse(409, "no_model", "Choose a model in the hub before analyzing.")
      );

      const error = await adapter.startAnalysis(makeRequest()).catch((caught: unknown) => caught);

      expect(error).toBeInstanceOf(AnalysisRequestError);
      expect((error as AnalysisRequestError).message).toBe(
        "Choose a model in the hub before analyzing."
      );
      expect((error as AnalysisRequestError).status).toBe(409);
    });
  });

  describe("getAnalysis", () => {
    it("reads the analysis by id", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, hubAnalysis({ status: "running" })));

      const snapshot = await adapter.getAnalysis("8e0f8a52-6c1f-4a7e-9d43-1b6b1f1d2c3a");

      expect(lastCall().url).toBe(`${BASE_URL}/analyses/8e0f8a52-6c1f-4a7e-9d43-1b6b1f1d2c3a`);
      expect(lastCall().init.method).toBe("GET");
      expect(snapshot.status).toBe("running");
    });

    it("throws a status-less error carrying the cause when the hub is unreachable", async () => {
      fetchImpl.mockRejectedValueOnce(new TypeError("Failed to fetch"));

      const error = await adapter.getAnalysis("a1").catch((caught: unknown) => caught);

      expect(error).toBeInstanceOf(AnalysisRequestError);
      expect((error as AnalysisRequestError).message).toBe("Failed to fetch");
      expect((error as AnalysisRequestError).status).toBeUndefined();
    });
  });

  describe("cancelAnalysis", () => {
    it("cancels the whole analysis", async () => {
      fetchImpl.mockResolvedValueOnce(jsonResponse(200, hubAnalysis({ status: "canceled" })));

      await adapter.cancelAnalysis("a1");

      expect(lastCall().url).toBe(`${BASE_URL}/analyses/a1/cancel`);
      expect(lastCall().init.method).toBe("POST");
      expect(lastCall().init.body).toBeUndefined();
    });

    it("throws the problem detail when the hub refuses", async () => {
      fetchImpl.mockResolvedValueOnce(problemResponse(404, "not_found", "No such analysis"));

      await expect(adapter.cancelAnalysis("a1")).rejects.toThrow("No such analysis");
    });
  });
});
