/* global console */

/**
 * Hub Locate Failure Diagnostics Adapter — implements
 * `ILocateFailureDiagnosticsPort` against Stylistic Hub API v1.
 *
 * Posts each suggestion the add-in could not locate to
 * `POST /diagnostics/locate-failures`. The hub answers `202` whether its log
 * is switched on or off, and joins the suggestion it already stored.
 * Fire-and-forget: every failure, including a `404` from a hub without the
 * route, is logged and swallowed.
 *
 * @module HubLocateFailureDiagnosticsAdapter
 */

import type { LocateFailureReport } from "../../domain/DocumentApplication.types";
import type { ILocateFailureDiagnosticsPort } from "../../domain/ports";
import type { HttpClient } from "../../infrastructure/http/HttpClient";
import {
  LOCATE_FAILURE_LABEL_MAX_LENGTH,
  LOCATE_FAILURE_MESSAGE_MAX_LENGTH,
  LOCATE_FAILURE_OBSERVED_TEXT_MAX_LENGTH,
  LOCATE_FAILURE_UNKNOWN_LABEL,
  LOCATE_FAILURES_ROUTE,
} from "./HubLocateFailureDiagnosticsAdapter.constants";
import type {
  LocateFailureHostInfo,
  LocateFailureRequestBody,
  LocateFailureRuntimeInfo,
} from "./HubLocateFailureDiagnosticsAdapter.types";
import { readHubErrorDetail } from "./HubProblemParser.helpers";

/** Sends non-blocking locate-failure reports to the hub's diagnostics log. */
export class HubLocateFailureDiagnosticsAdapter implements ILocateFailureDiagnosticsPort {
  constructor(
    private readonly http: HttpClient,
    private readonly runtimeInfo: LocateFailureRuntimeInfo
  ) {}

  /** Reports one not-found suggestion. Never throws. */
  async reportLocateFailure(report: LocateFailureReport): Promise<void> {
    try {
      await this.http.post(LOCATE_FAILURES_ROUTE, this.buildBody(report));
    } catch (error) {
      console.error(
        `[HubLocateFailureDiagnosticsAdapter] Locate failure not reported: ${readHubErrorDetail(error)}`
      );
    }
  }

  /** Maps a domain report to the hub body, within the contract's limits. */
  private buildBody(report: LocateFailureReport): LocateFailureRequestBody {
    const host = this.readHostSafely();

    return {
      suggestionId: report.suggestionId,
      documentId: report.documentId,
      stage: report.stage,
      message: this.label(report.message, LOCATE_FAILURE_MESSAGE_MAX_LENGTH),
      ...(report.observedText === undefined
        ? {}
        : {
            observedText: report.observedText.slice(0, LOCATE_FAILURE_OBSERVED_TEXT_MAX_LENGTH),
          }),
      addinVersion: this.label(this.runtimeInfo.addinVersion, LOCATE_FAILURE_LABEL_MAX_LENGTH),
      host: {
        platform: this.label(host.platform, LOCATE_FAILURE_LABEL_MAX_LENGTH),
        version: this.label(host.version, LOCATE_FAILURE_LABEL_MAX_LENGTH),
      },
    };
  }

  /** Reads the Word host, falling back to unknown labels when Office is not ready. */
  private readHostSafely(): LocateFailureHostInfo {
    try {
      return this.runtimeInfo.readHost();
    } catch {
      return { platform: LOCATE_FAILURE_UNKNOWN_LABEL, version: LOCATE_FAILURE_UNKNOWN_LABEL };
    }
  }

  /** Truncates a required string, replacing a blank one with the unknown label. */
  private label(value: string, maxLength: number): string {
    const trimmed = value.trim();
    return trimmed === "" ? LOCATE_FAILURE_UNKNOWN_LABEL : trimmed.slice(0, maxLength);
  }
}
