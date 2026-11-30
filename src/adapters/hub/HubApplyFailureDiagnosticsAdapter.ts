/* global console */

/**
 * Hub Apply Failure Diagnostics Adapter — implements
 * `IApplyFailureDiagnosticsPort` against Stylistic Hub API v1.
 *
 * Posts each suggestion the add-in could not apply to
 * `POST /diagnostics/apply-failures`. The hub answers `202` whether its log
 * is switched on or off, and joins the suggestion it already stored.
 * Fire-and-forget: every failure, including a `404` from a hub without the
 * route, is logged and swallowed.
 *
 * @module HubApplyFailureDiagnosticsAdapter
 */

import type { ApplyFailureReport } from "../../domain/DocumentApplication.types";
import type { IApplyFailureDiagnosticsPort } from "../../domain/ports";
import type { HttpClient } from "../../infrastructure/http/HttpClient";
import {
  APPLY_FAILURE_APPLIED_BEFORE_MAX_COUNT,
  APPLY_FAILURE_LABEL_MAX_LENGTH,
  APPLY_FAILURE_MESSAGE_MAX_LENGTH,
  APPLY_FAILURE_OBSERVED_TEXT_MAX_LENGTH,
  APPLY_FAILURE_UNKNOWN_LABEL,
  APPLY_FAILURES_ROUTE,
} from "./HubApplyFailureDiagnosticsAdapter.constants";
import type {
  ApplyFailureHostInfo,
  ApplyFailureRequestBody,
  ApplyFailureRuntimeInfo,
} from "./HubApplyFailureDiagnosticsAdapter.types";
import { readHubErrorDetail } from "./HubProblemParser.helpers";

/** Sends non-blocking apply-failure reports to the hub's diagnostics log. */
export class HubApplyFailureDiagnosticsAdapter implements IApplyFailureDiagnosticsPort {
  constructor(
    private readonly http: HttpClient,
    private readonly runtimeInfo: ApplyFailureRuntimeInfo
  ) {}

  /** Reports one not-found suggestion. Never throws. */
  async reportApplyFailure(report: ApplyFailureReport): Promise<void> {
    try {
      await this.http.post(APPLY_FAILURES_ROUTE, this.buildBody(report));
    } catch (error) {
      console.error(
        `[HubApplyFailureDiagnosticsAdapter] Apply failure not reported: ${readHubErrorDetail(error)}`
      );
    }
  }

  /** Maps a domain report to the hub body, within the contract's limits. */
  private buildBody(report: ApplyFailureReport): ApplyFailureRequestBody {
    const host = this.readHostSafely();

    return {
      suggestionId: report.suggestionId,
      documentId: report.documentId,
      reason: report.reason,
      stage: report.stage,
      message: this.label(report.message, APPLY_FAILURE_MESSAGE_MAX_LENGTH),
      ...(report.observedText === undefined
        ? {}
        : {
            observedText: report.observedText.slice(0, APPLY_FAILURE_OBSERVED_TEXT_MAX_LENGTH),
          }),
      ...(report.rebasedContext === undefined
        ? {}
        : {
            rebasedContext: report.rebasedContext.slice(0, APPLY_FAILURE_OBSERVED_TEXT_MAX_LENGTH),
          }),
      ...(report.observedTextUnavailable === undefined
        ? {}
        : { observedTextUnavailable: report.observedTextUnavailable }),
      ...(report.appliedBefore === undefined || report.appliedBefore.length === 0
        ? {}
        : { appliedBefore: report.appliedBefore.slice(-APPLY_FAILURE_APPLIED_BEFORE_MAX_COUNT) }),
      addinVersion: this.label(this.runtimeInfo.addinVersion, APPLY_FAILURE_LABEL_MAX_LENGTH),
      host: {
        platform: this.label(host.platform, APPLY_FAILURE_LABEL_MAX_LENGTH),
        version: this.label(host.version, APPLY_FAILURE_LABEL_MAX_LENGTH),
      },
    };
  }

  /** Reads the Word host, falling back to unknown labels when Office is not ready. */
  private readHostSafely(): ApplyFailureHostInfo {
    try {
      return this.runtimeInfo.readHost();
    } catch {
      return { platform: APPLY_FAILURE_UNKNOWN_LABEL, version: APPLY_FAILURE_UNKNOWN_LABEL };
    }
  }

  /** Truncates a required string, replacing a blank one with the unknown label. */
  private label(value: string, maxLength: number): string {
    const trimmed = value.trim();
    return trimmed === "" ? APPLY_FAILURE_UNKNOWN_LABEL : trimmed.slice(0, maxLength);
  }
}
