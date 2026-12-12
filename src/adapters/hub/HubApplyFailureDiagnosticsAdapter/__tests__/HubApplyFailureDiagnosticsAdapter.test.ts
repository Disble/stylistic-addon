/* global RequestInit */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { HttpClient } from "../../../../infrastructure/http/HttpClient";
import { HubApplyFailureDiagnosticsAdapter } from "../HubApplyFailureDiagnosticsAdapter";

/** Fetch stub shape that records each request the adapter makes. */
type FetchMock = ReturnType<typeof vi.fn> & typeof fetch;

/** Hub API v1 base URL the adapter under test targets. */
const BASE_URL = "https://localhost:3000/api/v1";
/** Apply-failure report posted by the tests. */
const REPORT = {
  suggestionId: "0123456789abcdef",
  documentId: "8f14e45f-ceea-467a-a866-051b5c2b1b1a",
  reason: "not-found" as const,
  stage: "context" as const,
  message: "Anchor no encontrado en el contexto",
};

describe("HubApplyFailureDiagnosticsAdapter", () => {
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
    runtimeInfo: ConstructorParameters<typeof HubApplyFailureDiagnosticsAdapter>[1] = {
      addinVersion: "1.2.0",
      readHost: () => ({ platform: "PC", version: "16.0.19127" }),
    }
  ): HubApplyFailureDiagnosticsAdapter {
    return new HubApplyFailureDiagnosticsAdapter(
      new HttpClient({ baseUrl: BASE_URL, fetchImpl, getAuthToken: () => "hub-token" }),
      runtimeInfo
    );
  }

  function sentBody(): unknown {
    const [, init] = fetchImpl.mock.calls[0] as [string, RequestInit];
    return JSON.parse(init.body as string);
  }

  it("posts the failure, the add-in version and the Word host to /diagnostics/apply-failures", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportApplyFailure(REPORT);

    const [url, init] = fetchImpl.mock.calls[0] as [string, RequestInit];
    expect(url).toBe(`${BASE_URL}/diagnostics/apply-failures`);
    expect(init.method).toBe("POST");
    expect(new Headers(init.headers).get("Authorization")).toBe("Bearer hub-token");
    expect(sentBody()).toEqual({
      ...REPORT,
      addinVersion: "1.2.0",
      host: { platform: "PC", version: "16.0.19127" },
    });
  });

  it("sends the earlier applied ids", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportApplyFailure({
      ...REPORT,
      appliedBefore: ["1111111111111111", "2222222222222222"],
    });

    expect(sentBody()).toEqual({
      ...REPORT,
      appliedBefore: ["1111111111111111", "2222222222222222"],
      addinVersion: "1.2.0",
      host: { platform: "PC", version: "16.0.19127" },
    });
  });

  it("keeps the most recent 200 applied ids", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const ids = Array.from({ length: 250 }, (_unused, index) =>
      index.toString(16).padStart(16, "0")
    );

    await makeAdapter().reportApplyFailure({ ...REPORT, appliedBefore: ids });

    expect(sentBody()).toMatchObject({ appliedBefore: ids.slice(50) });
  });

  it("omits an empty list of earlier applied ids", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportApplyFailure({ ...REPORT, appliedBefore: [] });

    expect(sentBody()).not.toHaveProperty("appliedBefore");
  });

  it("truncates every field to the hub's limits and fills blank ones", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const adapter = makeAdapter({
      addinVersion: "v".repeat(70),
      readHost: () => ({ platform: "p".repeat(70), version: "" }),
    });

    await adapter.reportApplyFailure({
      ...REPORT,
      message: "m".repeat(600),
    });

    expect(sentBody()).toMatchObject({
      message: "m".repeat(500),
      addinVersion: "v".repeat(64),
      host: { platform: "p".repeat(64), version: "unknown" },
    });
  });

  it("sends a blank failure message as unknown so the hub does not reject it", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));

    await makeAdapter().reportApplyFailure({ ...REPORT, message: "   " });

    expect(sentBody()).toMatchObject({ message: "unknown" });
  });

  it("swallows a 404 from a hub that lacks the route", async () => {
    fetchImpl.mockResolvedValueOnce(
      new Response(JSON.stringify({ status: 404, code: "not_found", detail: "No such route" }), {
        status: 404,
        headers: { "content-type": "application/problem+json" },
      })
    );

    await expect(makeAdapter().reportApplyFailure(REPORT)).resolves.toBeUndefined();
  });

  it("swallows network failures", async () => {
    fetchImpl.mockRejectedValueOnce(new TypeError("Failed to fetch"));

    await expect(makeAdapter().reportApplyFailure(REPORT)).resolves.toBeUndefined();
  });

  it("still reports when the Word host cannot be read", async () => {
    fetchImpl.mockResolvedValueOnce(new Response(null, { status: 202 }));
    const adapter = makeAdapter({
      addinVersion: "1.2.0",
      readHost: () => {
        throw new Error("Office.context is not ready");
      },
    });

    await expect(adapter.reportApplyFailure(REPORT)).resolves.toBeUndefined();
    expect(sentBody()).toMatchObject({ host: { platform: "unknown", version: "unknown" } });
  });
});
