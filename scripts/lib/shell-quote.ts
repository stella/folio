/** One POSIX shell word: single-quoted, so nothing inside it expands. */
export const shellQuote = (text: string): string =>
  `'${text.replaceAll("'", `'\\''`)}'`;

/** `text` as a regular expression that matches exactly it. */
export const escapeRegExp = (text: string): string =>
  text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
