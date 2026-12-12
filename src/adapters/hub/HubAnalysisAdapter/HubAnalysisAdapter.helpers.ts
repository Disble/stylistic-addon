import type { AnalysisProgress, ProfileStatus } from "../../../domain/analysis/Analysis.types";
import {
  HUB_ANALYSIS_PASSES,
  HUB_ANALYSIS_SECTIONS,
  HUB_PROFILE_STATUSES,
  HUB_VERSION_PATTERN,
} from "./HubAnalysisAdapter.constants";

/**
 * Whether a hub version is the minimum release or a later one. A pre-release
 * of the minimum comes before it, and a version that cannot be read is never
 * at least the minimum.
 *
 * @param version - The version the hub reports.
 * @param minimum - The first release that qualifies.
 * @returns True when `version` is `minimum` or later.
 */
export function isHubVersionAtLeast(version: string, minimum: string): boolean {
  const actual = HUB_VERSION_PATTERN.exec(version.trim());
  const required = HUB_VERSION_PATTERN.exec(minimum);
  if (!actual || !required) {
    return false;
  }

  for (let part = 1; part <= 3; part += 1) {
    const difference = Number(actual[part]) - Number(required[part]);
    if (difference !== 0) {
      return difference > 0;
    }
  }

  return actual[4] === undefined || required[4] !== undefined;
}

/**
 * Reads the live progress of a hub analysis.
 *
 * @param value - The `progress` field as the hub sent it, if it sent one.
 * @returns The progress, `null` when the hub says no part runs, or `undefined`
 * when the field is absent or is not a pass and section this add-in knows.
 */
export function readAnalysisProgress(value: unknown): AnalysisProgress | null | undefined {
  if (value === null) {
    return null;
  }
  if (typeof value !== "object" || value === undefined) {
    return undefined;
  }

  const { pass, section } = value as Record<string, unknown>;
  const knownPass = HUB_ANALYSIS_PASSES.find((candidate) => candidate === pass);
  const knownSection = HUB_ANALYSIS_SECTIONS.find((candidate) => candidate === section);
  return knownPass && knownSection ? { pass: knownPass, section: knownSection } : undefined;
}

/**
 * Reads the background profile update status of a hub analysis.
 *
 * @param value - The `profile` field as the hub sent it, if it sent one.
 * @returns The status, or `undefined` when it is absent or not one this add-in knows.
 */
export function readProfileStatus(value: unknown): ProfileStatus | undefined {
  return HUB_PROFILE_STATUSES.find((candidate) => candidate === value);
}
