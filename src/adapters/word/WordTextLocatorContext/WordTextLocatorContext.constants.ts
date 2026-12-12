import { WordTextLocatorAdapter } from "../WordTextLocatorAdapter";
import type { TextLocator } from "./WordTextLocatorContext.types";

/** Shared default locator instance handed to Word adapter workflows that do not inject their own. */
export const DEFAULT_TEXT_LOCATOR: TextLocator = new WordTextLocatorAdapter();
