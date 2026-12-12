/**
 * Shared contracts for Word text location collaborators.
 *
 * These types define the adapter-facing boundary without forcing downstream
 * consumers to import the concrete `WordTextLocatorAdapter` implementation.
 * This module also acts as the authorized composition point for the default
 * locator singleton used by the current Word-side workflows.
 *
 * @module WordTextLocatorContext
 */

import { DEFAULT_TEXT_LOCATOR } from "./WordTextLocatorContext.constants";
import type { TextLocator } from "./WordTextLocatorContext.types";

/** Returns the authorized singleton locator for Word adapter workflows. */
export function getDefaultTextLocator(): TextLocator {
  return DEFAULT_TEXT_LOCATOR;
}
