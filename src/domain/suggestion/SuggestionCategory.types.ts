/** How many suggestions of one editorial category have been marked. */
export interface CategoryTally {
  /** Category without case or diacritics, the identity the tally groups by. */
  key: string;

  /** Category as it reads to the user: its display name, or the label the backend sent. */
  label: string;

  /** Number of marked suggestions in the category. */
  count: number;
}
