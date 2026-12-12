import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { HttpClient } from "../HttpClient";
import { HttpError } from "../../HttpError";

/** Type of the mocked global fetch. */
type FetchMock = ReturnType<typeof vi.fn> & typeof fetch;

/** Installs and returns a mocked global fetch. */
function createFetchMock(): FetchMock {
  return vi.fn() as unknown as FetchMock;
}

/** Builds a JSON fetch response. */
function makeJsonResponse(status: number, body: unknown): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "content-type": "application/json" },
  });
}

/** Builds a fetch response without a body. */
function makeEmptyResponse(status: number): Response {
  return new Response(null, { status });
}

/** Builds a plain-text fetch response. */
function makeTextResponse(status: number, body: string): Response {
  return new Response(body, {
    status,
    headers: { "content-type": "text/plain" },
  });
}

describe("HttpClient.get", () => {
  let fetchImpl: FetchMock;

  beforeEach(() => {
    fetchImpl = createFetchMock();
  });

  afterEach(() => {
    vi.restoreAllMocks();
  });

  it("issues a GET against the joined base URL and parses JSON", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, { value: 42 }));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    const body = await client.get<{ value: number }>("/api/user/preferences");

    expect(body).toEqual({ value: 42 });
    expect(fetchImpl).toHaveBeenCalledTimes(1);
    const [input, init] = fetchImpl.mock.calls[0] as [string, Parameters<typeof fetch>[1]];
    expect(input).toBe("http://api.example/api/user/preferences");
    expect(init.method).toBe("GET");
    expect(init.body).toBeUndefined();
  });

  it("parses application/problem+json error bodies as JSON", async () => {
    const problem = {
      title: "Not Found",
      status: 404,
      detail: "No such analysis",
      code: "not_found",
    };
    fetchImpl.mockResolvedValueOnce(
      new Response(JSON.stringify(problem), {
        status: 404,
        headers: { "content-type": "application/problem+json" },
      })
    );
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    const error = await client.get("/analyses/a1").catch((caught: unknown) => caught);

    expect(error).toBeInstanceOf(HttpError);
    expect((error as HttpError).body).toEqual(problem);
  });

  it("attaches the bearer token from the provider when present", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({
      baseUrl: "http://api.example",
      fetchImpl,
      getAuthToken: () => "tok-1",
    });

    await client.get("/x");

    const [, init] = fetchImpl.mock.calls[0] as [string, Parameters<typeof fetch>[1]];
    const headers = new Headers(init.headers);
    expect(headers.get("authorization")).toBe("Bearer tok-1");
  });

  it("omits the Authorization header when the provider returns undefined", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({
      baseUrl: "http://api.example",
      fetchImpl,
      getAuthToken: () => undefined,
    });

    await client.get("/x");

    const [, init] = fetchImpl.mock.calls[0] as [string, Parameters<typeof fetch>[1]];
    const headers = new Headers(init.headers);
    expect(headers.get("authorization")).toBeNull();
  });
});

describe("HttpClient.put", () => {
  let fetchImpl: FetchMock;

  beforeEach(() => {
    fetchImpl = createFetchMock();
  });

  it("serializes the JSON body and sets Content-Type", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, { ok: true }));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await client.put("/api/user/preferences", { correctionInstructions: "vigilá X" });

    const [, init] = fetchImpl.mock.calls[0] as [string, Parameters<typeof fetch>[1]];
    expect(init.method).toBe("PUT");
    expect(init.body).toBe(JSON.stringify({ correctionInstructions: "vigilá X" }));
    const headers = new Headers(init.headers);
    expect(headers.get("content-type")).toBe("application/json");
  });

  it("serializes a null body as JSON null", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await client.put("/api/user/preferences", { correctionInstructions: null });

    const [, init] = fetchImpl.mock.calls[0] as [string, Parameters<typeof fetch>[1]];
    expect(init.body).toBe(JSON.stringify({ correctionInstructions: null }));
  });
});

describe("HttpClient — error handling", () => {
  let fetchImpl: FetchMock;

  beforeEach(() => {
    fetchImpl = createFetchMock();
  });

  it("throws an HttpError carrying the parsed JSON body for non-2xx responses", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(401, { error: "unauthenticated" }));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    const promise = client.get("/x");

    await expect(promise).rejects.toBeInstanceOf(HttpError);
    await expect(promise).rejects.toMatchObject({
      status: 401,
      body: { error: "unauthenticated" },
    });
  });

  it("preserves a textual body when the response is not JSON", async () => {
    fetchImpl.mockResolvedValueOnce(makeTextResponse(500, "boom"));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await expect(client.get("/x")).rejects.toMatchObject({
      status: 500,
      body: "boom",
    });
  });

  it("returns null for empty 204 responses", async () => {
    fetchImpl.mockResolvedValueOnce(makeEmptyResponse(204));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await expect(client.get("/x")).resolves.toBeNull();
  });

  it("propagates network errors as-is", async () => {
    const networkError = new TypeError("Failed to fetch");
    fetchImpl.mockRejectedValueOnce(networkError);
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await expect(client.get("/x")).rejects.toBe(networkError);
  });
});

describe("HttpClient — base URL handling", () => {
  let fetchImpl: FetchMock;

  beforeEach(() => {
    fetchImpl = createFetchMock();
  });

  it("strips a trailing slash from the base URL before joining", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({ baseUrl: "http://api.example/", fetchImpl });

    await client.get("/x");

    const [input] = fetchImpl.mock.calls[0] as [string];
    expect(input).toBe("http://api.example/x");
  });

  it("accepts a relative path without a leading slash", async () => {
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await client.get("api/user/preferences");

    const [input] = fetchImpl.mock.calls[0] as [string];
    expect(input).toBe("http://api.example/api/user/preferences");
  });
});

describe("HttpClient — request options and defaults", () => {
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it("sends caller-provided extra headers, overriding the defaults", async () => {
    const fetchImpl = createFetchMock();
    fetchImpl.mockResolvedValueOnce(makeJsonResponse(200, {}));
    const client = new HttpClient({ baseUrl: "http://api.example", fetchImpl });

    await client.get("/x", { headers: { "X-Trace": "abc", Accept: "text/plain" } });

    const [, init] = fetchImpl.mock.calls[0] as [string, { headers: Headers }];
    expect(init.headers.get("X-Trace")).toBe("abc");
    expect(init.headers.get("Accept")).toBe("text/plain");
  });

  it("falls back to the global fetch when no fetch implementation is injected", async () => {
    const globalFetch = createFetchMock();
    globalFetch.mockResolvedValueOnce(makeJsonResponse(200, { ok: true }));
    vi.stubGlobal("fetch", globalFetch);

    const result = await new HttpClient({ baseUrl: "http://api.example" }).get("/x");

    expect(result).toEqual({ ok: true });
    expect(globalFetch).toHaveBeenCalledOnce();
  });
});
