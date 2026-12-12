import { describe, expect, it } from "vitest";
import { HttpError } from "../../../infrastructure/http/HttpError";
import { readHubErrorDetail, readHubErrorStatus } from "../HubProblemParser.helpers";

/** Builds an HttpError carrying the given parsed body. */
function makeHttpError(body: unknown, status = 400): HttpError {
  return new HttpError({ status, statusText: "Bad Request", body });
}

describe("readHubErrorDetail", () => {
  it("prefers the trimmed problem detail", () => {
    expect(readHubErrorDetail(makeHttpError({ detail: "  real cause  ", title: "T" }))).toBe(
      "real cause"
    );
  });

  it("falls back to the title when the detail is blank", () => {
    expect(readHubErrorDetail(makeHttpError({ detail: "   ", title: "Title" }))).toBe("Title");
  });

  it("falls back to the HttpError message when the body is not an object", () => {
    expect(readHubErrorDetail(makeHttpError("plain text"))).toBe("HTTP 400 Bad Request");
    expect(readHubErrorDetail(makeHttpError(null))).toBe("HTTP 400 Bad Request");
  });

  it("uses the trimmed message of a transport failure", () => {
    expect(readHubErrorDetail(new TypeError("  offline "))).toBe("offline");
  });

  it("reports an unknown error for blank messages and non-Error values", () => {
    expect(readHubErrorDetail(new Error("   "))).toBe("error desconocido");
    expect(readHubErrorDetail("boom")).toBe("error desconocido");
  });
});

describe("readHubErrorStatus", () => {
  it("returns the HTTP status of an HttpError", () => {
    expect(readHubErrorStatus(makeHttpError({}, 503))).toBe(503);
  });

  it("returns undefined when the request never got a response", () => {
    expect(readHubErrorStatus(new TypeError("offline"))).toBeUndefined();
  });
});
