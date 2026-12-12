/** File extensions of the documents Word opens; a title drops them. */
export const WORD_FILE_EXTENSION_PATTERN = /\.(docx|docm|doc|dotx|dotm|dot|rtf|odt)$/i;

/** A url that names its scheme (`https://…`), whose name may carry a query, a hash and escapes. */
export const URL_WITH_SCHEME_PATTERN = /^[a-z][a-z\d+.-]*:\/\//i;
