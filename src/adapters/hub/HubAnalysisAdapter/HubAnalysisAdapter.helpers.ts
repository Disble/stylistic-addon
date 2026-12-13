import { HUB_VERSION_PATTERN } from "./HubAnalysisAdapter.constants";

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
