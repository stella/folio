/**
 * Spaces a reader cannot tell apart. Word text often holds a no-break space
 * (after a one-letter preposition, inside a date or an amount) where a query
 * types an ordinary one, so a search treats them as the same character.
 */
const SPACE = /[    ]/u;
const SPACES = /[    ]/gu;
const SPACE_CLASS = "[ \\u00a0\\u2007\\u202f]";

const escapeLiteral = (text: string): string =>
  text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** A global expression for `query` whose spaces match any space. */
export const spaceTolerantExpression = (
  query: string,
  matchCase: boolean,
): RegExp =>
  new RegExp(
    query.split(SPACE).map(escapeLiteral).join(SPACE_CLASS),
    matchCase ? "gu" : "giu",
  );

/** Length-preserving: every space is one UTF-16 unit, so offsets line up. */
const withPlainSpaces = (text: string): string => text.replace(SPACES, " ");

type SpaceTolerantReplacementOptions = {
  text: string;
  find: string;
  replace: string;
};

/**
 * How `find` occurs in `text` when it does not occur exactly: the one span
 * that differs from it only in which spaces it uses, with `replace` keeping
 * the block's own spaces where it repeats the start or end of `find`.
 * Undefined when `find` occurs exactly, or not exactly once this way.
 */
export const spaceTolerantReplacement = ({
  text,
  find,
  replace,
}: SpaceTolerantReplacementOptions):
  { find: string; replace: string } | undefined => {
  if (!SPACE.test(find) || text.includes(find)) return undefined;
  const plainText = withPlainSpaces(text);
  const plainFind = withPlainSpaces(find);
  const at = plainText.indexOf(plainFind);
  if (at < 0 || plainText.includes(plainFind, at + 1)) return undefined;
  const matched = text.slice(at, at + find.length);
  const plainReplace = withPlainSpaces(replace);
  let prefix = 0;
  while (
    prefix < plainFind.length &&
    prefix < plainReplace.length &&
    plainFind[prefix] === plainReplace[prefix]
  )
    prefix += 1;
  let suffix = 0;
  while (
    suffix < plainFind.length - prefix &&
    suffix < plainReplace.length - prefix &&
    plainFind[plainFind.length - 1 - suffix] ===
      plainReplace[plainReplace.length - 1 - suffix]
  )
    suffix += 1;
  return {
    find: matched,
    replace:
      matched.slice(0, prefix) +
      replace.slice(prefix, replace.length - suffix) +
      matched.slice(matched.length - suffix),
  };
};
