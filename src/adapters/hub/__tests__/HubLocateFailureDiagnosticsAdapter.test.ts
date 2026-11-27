/* global RequestInit */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { HttpClient } from "../../../infrastructure/http/HttpClient";
import { HubLocateFailureDiagnosticsAdapter } from "../HubLocateFailureDiagnosticsAdapter";

type FetchMock = ReturnType<typeof vi.fn> & typeof fetch;

const BASE_URL = "https://localhost:3000/api/v1";
const REPORT = {
  suggestionId: "0123456789abcdef",
  documentId: "8f14e45f-ceea-467a-a866-051b5c2b1b1a",
  stage: "context" as const,
  message: "Anchor no encontrado en el contexto",
  observedText: "El reloj y los audífonos fueron un regalo.",
};

describe("HubLocateFailureDiagnosticsAdapter", () => {
  let fetchImpl: FetchMock;

  beforeEach(() => {
    fetchImpl = vi.fn() as unknown as FetchMock;
    vi.spyOn(console, "log").mockImplementation(() => {});
    vi.spyOn(console, "error").mockImplementation(() => {});
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  function makeAdapter(
    runtimeInfo: ConstructorParameters<typeof HubLocateFailureDiagnosticsAdapter>[1] = {
      addinVersion: "1.2.0",
      readHost: () => ({ platform: "PC", version: "16.0.19127" }),
    }
  ): HubLocateFailureDiagnosticsAdapter {
    return new HubLocateFailureDiagnosticsAdapter(
      new HttpClient({ baseUrl: BASE_URL, fetchImpl, getAuthToken: () => "hub-token" }),
      runtimeInfo
    );
  }

  function sentBody(): unknown {
    const [, init] = fetchImpl.mock.calls[0] as [string, RequestInit];
    return JSON.parse(init.body as string);
  }

  it("posts the failure, the add-in version and the Word host to /diagnostics/locate-failures", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportLocateFailure(REPORT);

    const [url, init] = fetchImpl.mock.calls[0] as [string, RequestInit];
    expect(url).toBe(`${BASE_URL}/diagnostics/locate-failures`);
    expect(init.method).toBe("POST");
    expect(new Headers(init.headers).get("Authorization")).toBe("Bearer hub-token");
    expect(sentBody()).toEqual({
      ...REPORT,
      addinVersion: "1.2.0",
      host: { platform: "PC", version: "16.0.19127" },
    });
  });

  it("omits observedText when the add-in observed nothing", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const { observedText: _observedText, ...withoutObservedText } = REPORT;

    await makeAdapter().reportLocateFailure(withoutObservedText);

    expect(sentBody()).not.toHaveProperty("observedText");
  });

  it("truncates every field to the hub's limits and fills blank ones", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const adapter = makeAdapter({
      addinVersion: "v".repeat(70),
      readHost: () => ({ platform: "p".repeat(70), version: "" }),
    });

    await adapter.reportLocateFailure({
      ...REPORT,
      message: "m".repeat(600),
      observedText: "o".repeat(5000),
    });

    expect(sentBody()).toMatchObject({
      message: "m".repeat(500),
      observedText: "o".repeat(4000),
      addinVersion: "v".repeat(64),
      host: { platform: "p".repeat(64), version: "unknown" },
    });
  });

  it("sends a blank failure message as unknown so the hub does not reject it", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportLocateFailure({ ...REPORT, message: "   " });

    expect(sentBody()).toMatchObject({ message: "unknown" });
  });

  it("swallows a 404 from a hub that lacks the route", async () => {
    fetchImpl.mockResolvedValueOnce(
      new Response(JSON.stringify({ status: 404, code: "not_found", detail: "No such route" }), {
        status: 404,
        headers: { "content-type": "application/problem+json" },
      })
    );

    await expect(makeAdapter().reportLocateFailure(REPORT)).resolves.toBeUndefined();
  });

  it("swallows network failures", async () => {
    fetchImpl.mockRejectedValueOnce(new TypeError("Failed to fetch"));

    await expect(makeAdapter().reportLocateFailure(REPORT)).resolves.toBeUndefined();
  });

  it("still reports when the Word host cannot be read", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const adapter = makeAdapter({
      addinVersion: "1.2.0",
      readHost: () => {
        throw new Error("Office.context is not ready");
      },
    });

    await expect(adapter.reportLocateFailure(REPORT)).resolves.toBeUndefined();
    expect(sentBody()).toMatchObject({ host: { platform: "unknown", version: "unknown" } });
  });
});
