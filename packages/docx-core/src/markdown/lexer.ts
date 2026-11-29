/**
 * One `marked` configuration for every markdown surface in docx-core. Plain
 * markdown (`compileMarkdownToContent`) and the legal-source compiler read the
 * same GFM token stream; the legal profile adds a block-level extension that
 * turns an `@directive` line into its own token so the line never merges into
 * a neighbouring paragraph.
 */
import {
  Marked,
  type Token,
  type TokenizerExtension,
  type Tokens,
} from "marked";

import { itemBefore } from "../ops/listItems";

/** A `@directive [argument]` line of a legal draft, tokenized as its own block. */
export type LegalDirectiveToken = {
  type: "legalDirective";
  raw: string;
  /** Lower-cased, with the leading `@` (`@clause`, `@doc`). */
  directive: string;
  /** The rest of the line, trimmed; empty when the directive stands alone. */
  argument: string;
};

const LEGAL_DIRECTIVE_TOKEN_TYPE = "legalDirective";

// A directive is `@` plus an identifier at the start of a line. Leading
// indentation is tolerated (models indent freely); `@` followed by anything
// else (`@ 5%`) is ordinary prose.
const DIRECTIVE_LINE_PATTERN =
  /^[ \t]*@(?<name>[A-Za-z][A-Za-z0-9_-]*)(?<argument>[^\n]*)(?:\n|$)/u;
// Line-anchored (`m`) so it serves both the block-start lookahead over a
// multi-line remainder and the per-line boundary pass in `lexLegalSource`.
const DIRECTIVE_LINE_START_PATTERN = /^[ \t]*@[A-Za-z]/mu;

const legalDirectiveExtension: TokenizerExtension = {
  name: LEGAL_DIRECTIVE_TOKEN_TYPE,
  level: "block",
  // Lets marked's paragraph tokenizer stop a paragraph right before the next
  // directive line instead of swallowing it as a soft-wrapped continuation.
  start: (src) => {
    const index = src.search(DIRECTIVE_LINE_START_PATTERN);
    return index === -1 ? undefined : index;
  },
  tokenizer: (src) => {
    const match = DIRECTIVE_LINE_PATTERN.exec(src);
    const name = match?.groups?.["name"];
    if (!match || name === undefined) {
      return undefined;
    }
    const token: LegalDirectiveToken = {
      type: LEGAL_DIRECTIVE_TOKEN_TYPE,
      raw: match[0],
      directive: `@${name.toLowerCase()}`,
      argument: (match.groups?.["argument"] ?? "").trim(),
    };
    return token;
  },
};

// Instances, not `marked.use`: the global `marked` singleton is shared with
// every other consumer in the process, and the directive extension must only
// apply to legal drafts.
const plainMarkdown = new Marked({ gfm: true });
const legalMarkdown = new Marked({
  gfm: true,
  extensions: [legalDirectiveExtension],
});

/** GFM block tokens of a markdown document. */
export const lexMarkdown = (source: string): Token[] =>
  plainMarkdown.lexer(separateBlockLines(source, { directives: false }).text);

export const visitMarkdownTokens = (
  tokens: Token[],
  visit: (token: Token) => void,
): void => {
  plainMarkdown.walkTokens(tokens, visit);
};

export type LegalSourceLexResult = {
  tokens: Token[];
  /** Maps a line number in the lexed text back to the author's source. */
  originalLineOf: (line: number) => number;
};

// A GFM table's delimiter row: dash cells with optional alignment colons.
const TABLE_DELIMITER_CELL_PATTERN = /^:?-+:?$/u;
// An opening or closing code fence; its content is never prepared.
const CODE_FENCE_PATTERN = /^ {0,3}(?<fence>`{3,}|~{3,})/u;
// A line that ends a table's rows (as marked reads them): a quote, heading,
// list item, fence, HTML block, or thematic break.
const TABLE_INTERRUPT_PATTERN =
  /^ {0,3}(?:>|#{1,6}(?:[ \t]|$)|[-*+](?:[ \t]|$)|\d{1,9}[.)](?:[ \t]|$)|`{3}|~{3}|<|(?:[-*_][ \t]*){3,}$)/u;

/** The cells of a pipe-table row, with the outer pipes dropped. */
const tableCells = (line: string): string[] => {
  const inner = line
    .trim()
    .replace(/^\|/u, "")
    .replace(/(?<!\\)\|$/u, "");
  return inner.split(/(?<!\\)\|/u).map((cell) => cell.trim());
};

const isTableDelimiterRow = (line: string): boolean =>
  line.includes("|") &&
  tableCells(line).every((cell) => TABLE_DELIMITER_CELL_PATTERN.test(cell));

/**
 * A pipe table starts on `lines[index]`: a header row at the left margin with
 * a delimiter row of as many cells under it. An indented table belongs to the
 * list item above it and is left alone.
 */
const startsTable = (lines: readonly string[], index: number): boolean => {
  const line = lines[index];
  const next = lines[index + 1];
  return (
    line !== undefined &&
    next !== undefined &&
    /^[^ \t]/u.test(line) &&
    line.includes("|") &&
    !isTableDelimiterRow(line) &&
    isTableDelimiterRow(next) &&
    tableCells(line).length === tableCells(next).length
  );
};

/**
 * Some lines always start a block: a legal draft's directive and a pipe
 * table. marked's paragraph tokenizer stops in front of them, but its list
 * and blockquote tokenizers treat any following non-blank line as lazy
 * continuation, so `- item\n@clause Next` would swallow the directive and
 * `- item\n| a | b |\n| - | - |` would leave the table as literal pipes in
 * the item's text. Inserting one blank line before every such line that
 * lacks one gives every tokenizer the same boundary. Code fences and the rows
 * of a table already open (up to a blank line or a line that starts another
 * block) are left as written; the returned map keeps
 * diagnostics on the author's line numbers.
 */
const separateBlockLines = (
  source: string,
  { directives }: { directives: boolean },
): { text: string; originalLineOf: (line: number) => number } => {
  const lines = source.split("\n");
  const output: string[] = [];
  // insertedBefore[i]: blank lines added ahead of output line i (0-based).
  const insertedBefore: number[] = [];
  let inserted = 0;
  let fence: string | null = null;
  let inTable = false;
  for (const [index, line] of lines.entries()) {
    const fenceMark = CODE_FENCE_PATTERN.exec(line)?.groups?.["fence"];
    const previous = output.at(-1);
    const directive = directives && DIRECTIVE_LINE_START_PATTERN.test(line);
    const table = !inTable && startsTable(lines, index);
    if (
      fence === null &&
      (line.trim() === "" || directive || TABLE_INTERRUPT_PATTERN.test(line))
    )
      inTable = false;
    if (
      fence === null &&
      (directive || table) &&
      index > 0 &&
      previous !== undefined &&
      previous.trim() !== ""
    ) {
      output.push("");
      insertedBefore.push(inserted);
      inserted += 1;
    }
    if (fence === null && table) inTable = true;
    if (fenceMark !== undefined) {
      if (fence === null) fence = fenceMark;
      else if (fenceMark[0] === fence[0] && fenceMark.length >= fence.length)
        fence = null;
    }
    output.push(line);
    insertedBefore.push(inserted);
  }
  return {
    text: output.join("\n"),
    originalLineOf: (line) =>
      line - (itemBefore(insertedBefore, line) ?? inserted),
  };
};

/** GFM block tokens of a legal draft, with `@directive` lines as {@link LegalDirectiveToken}s. */
export const lexLegalSource = (source: string): LegalSourceLexResult => {
  const prepared = separateBlockLines(source, { directives: true });
  return {
    tokens: legalMarkdown.lexer(prepared.text),
    originalLineOf: prepared.originalLineOf,
  };
};

/** Inline tokens (emphasis, code spans, links, breaks) of one paragraph's text. */
export const lexInlineMarkdown = (text: string): Token[] =>
  plainMarkdown.Lexer.lexInline(text, plainMarkdown.defaults);

export const isLegalDirectiveToken = (
  token: Token,
): token is LegalDirectiveToken => token.type === LEGAL_DIRECTIVE_TOKEN_TYPE;

// marked's `Token` union carries a `Tokens.Generic` member whose `type: string`
// overlaps every literal (and whose `any` index signature absorbs the whole
// union, so `Exclude` can't strip it). A plain `token.type === "x"` guard thus
// narrows to `Tokens.X | Tokens.Generic` and field access stays `any`. This
// predicate maps the discriminator to the concrete token; the runtime type is
// exactly the one the discriminator matched because marked only emits Generic
// for custom extensions, and the one extension registered here has its own
// predicate above.
type HandledTokens = {
  blockquote: Tokens.Blockquote;
  code: Tokens.Code;
  codespan: Tokens.Codespan;
  del: Tokens.Del;
  em: Tokens.Em;
  heading: Tokens.Heading;
  html: Tokens.HTML;
  link: Tokens.Link;
  list: Tokens.List;
  list_item: Tokens.ListItem;
  paragraph: Tokens.Paragraph;
  strong: Tokens.Strong;
  table: Tokens.Table;
  text: Tokens.Text;
};

export const isTokenType = <T extends keyof HandledTokens>(
  token: Token,
  type: T,
): token is HandledTokens[T] => token.type === type;
