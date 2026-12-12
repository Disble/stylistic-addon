import { CATEGORY_DIACRITIC_PATTERN, KNOWN_CATEGORIES } from "./SuggestionCategory.constants";
import type { CategoryTally } from "./SuggestionCategory.types";

/** Reduces a category to its identity: trimmed, lowercase and without diacritics. */
export function normalizeCategoryKey(category: string): string {
  return category.trim().normalize("NFD").replace(CATEGORY_DIACRITIC_PATTERN, "").toLowerCase();
}

/**
 * Counts the categories of the suggestions already marked.
 *
 * Known categories come first in their fixed order, then any other category in
 * the order it was first marked. A category nothing was marked in is omitted,
 * and a blank category is ignored.
 *
 * @param categories - The category of each suggestion marked so far.
 * @returns One entry per category that has at least one marked suggestion.
 */
export function tallyMarkedCategories(categories: readonly string[]): CategoryTally[] {
  const unknownByKey = new Map<string, CategoryTally>();
  const counts = new Map<string, number>();
  for (const category of categories) {
    const key = normalizeCategoryKey(category);
    if (key === "") {
      continue;
    }
    counts.set(key, (counts.get(key) ?? 0) + 1);
    if (!KNOWN_CATEGORIES.some((known) => known.key === key) && !unknownByKey.has(key)) {
      unknownByKey.set(key, { key, label: category.trim(), count: 0 });
    }
  }

  return [...KNOWN_CATEGORIES, ...unknownByKey.values()]
    .map(({ key, label }) => ({ key, label, count: counts.get(key) ?? 0 }))
    .filter((entry) => entry.count > 0);
}
