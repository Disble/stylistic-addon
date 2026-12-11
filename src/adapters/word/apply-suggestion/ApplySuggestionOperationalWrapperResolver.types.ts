/** Result of resolving or creating an operational wrapper. */
export type ApplySuggestionOperationalWrapperResolution =
  | {
      /** Successful resolution branch. */
      kind: "success";

      /** Reusable or newly created wrapper. */
      wrapper: Word.ContentControl;

      /** Whether this call created the wrapper, as opposed to reusing one. */
      created: boolean;
    }
  | {
      /** Fail-closed resolution branch. */
      kind: "error";

      /** Stable fail-closed error message. */
      error: string;
    };
