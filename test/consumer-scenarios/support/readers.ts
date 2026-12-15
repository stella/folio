/**
 * Cross-reader agreement over one saved package: `getContent()`, the AI
 * snapshot a bridge reads, the `read_document` rows a model reads, and
 * `docxToMarkdown`. The block view and its normalization (a bullet is "a
 * bullet" whatever its glyph; a heading's style-id label is not a number)
 * follow `packages/agents/src/reader-consistency.test.ts`, which pins one
 * numbered fixture from source; this one runs over whatever a scenario
 * produced, from the packed packages.
 */

import { marked, type Token } from "marked";

import {
  createReviewerBridge,
  executeFolioToolCallUntyped,
} from "@stll/folio-agents";
import type {
  FolioAIBlock,
  FolioAIParagraphBlock,
} from "@stll/folio-core/ai-edits";
import { docxToMarkdown, isFolioAIContentBlock } from "@stll/folio-core/server";

import { openReviewer, toArrayBuffer } from "./documents.ts";
import { htmlTableViews } from "./html-table-views.ts";
import { featureIndex } from "./targets.ts";

/** What one reader says about one block. */
export type BlockView = {
  text: string;
  kind: "heading" | "listItem" | "paragraph";
  /** One-based heading level; absent when the reader shows no heading. */
  headingLevel?: number;
  /** The number or bullet a reader sees beside the text; absent when none. */
  number?: string;
};

type ContentBlock = Pick<
  FolioAIParagraphBlock,
  | "id"
  | "kind"
  | "text"
  | "headingLevel"
  | "displayLabel"
  | "styleId"
  | "statedNumbering"
  | "table"
  | "listReference"
>;

const isParagraphBlock = (
  block: FolioAIBlock,
): block is FolioAIParagraphBlock => {
  switch (block.kind) {
    case "paragraph":
    case "heading":
    case "listItem":
      return true;
    case "diagnostic":
      return false;
    default: {
      const unreachable: never = block;
      throw new Error(`Unhandled content block: ${unreachable}`);
    }
  }
};

export const paragraphBlocks = (
  blocks: readonly FolioAIBlock[],
): FolioAIParagraphBlock[] => blocks.filter(isParagraphBlock);

/** A bullet reads as `-` in Markdown and as its glyph elsewhere. */
export const BULLET = "(bullet)";

const normalizeNumber = (
  marker: string | undefined,
  format: string | undefined,
): string | undefined => {
  if (marker === undefined || marker.length === 0) {
    return undefined;
  }
  return format === "bullet" ? BULLET : marker;
};

const view = (
  text: string,
  kind: BlockView["kind"],
  headingLevel: number | undefined,
  number: string | undefined,
): BlockView => ({
  text,
  kind,
  ...(headingLevel === undefined ? {} : { headingLevel }),
  ...(number === undefined ? {} : { number }),
});

const asKind = (kind: string): BlockView["kind"] =>
  kind === "heading" || kind === "listItem" ? kind : "paragraph";

/** `getContent()` / snapshot block → view. Number formats come from package numbering. */
export const contentView = (
  block: ContentBlock,
  numberingFormats: ReadonlyMap<string, string>,
): BlockView => {
  const format =
    block.listReference === undefined
      ? undefined
      : numberingFormats.get(
          `${block.listReference.numId}:${block.listReference.level}`,
        );
  const hasNumberLabel =
    block.displayLabel !== undefined && block.displayLabel !== block.styleId;
  if (hasNumberLabel && format === undefined) {
    throw new Error(
      `Missing numbering format for displayed label ${block.displayLabel}`,
    );
  }
  return view(
    // Markdown keeps no leading or trailing blanks; neither side is compared on them.
    block.text.trim(),
    asKind(block.kind),
    block.headingLevel,
    hasNumberLabel ? normalizeNumber(block.displayLabel, format) : undefined,
  );
};

/** `[^1]: note text`, the note trailer after the body. */
const NOTE_REFERENCE = /\[\^[^\]]+\]/gu;

/**
 * Markdown writes a note reference as `[^n]` in document order; the block
 * text carries the reference mark itself. A line whose references stand where
 * the block text has a short mark reads as that block text.
 */
const matchNoteReferences = (line: string, text: string): string => {
  const [head = "", ...rest] = line.split(NOTE_REFERENCE);
  if (rest.length === 0) return line;
  const escape = (part: string) => part.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  const mark = "[\\p{L}\\p{N}*†‡]{1,6}";
  const match = new RegExp(
    `^(?<start>.*)${rest.map((part) => mark + escape(part)).join("")}$`,
    "u",
  ).exec(text);
  const start = match?.groups?.["start"];
  return start !== undefined && head.endsWith(start)
    ? head.slice(0, head.length - start.length) + text
    : line;
};

const LIST_MARKER = /^[ \t]*(?<marker>\S+)[ \t]+$/u;
const inlineTokens = (token: Token) => {
  if (!("tokens" in token) || token.tokens === undefined) {
    throw new Error(`Markdown token ${token.type} is missing inline tokens`);
  }
  return token.tokens;
};

const hasInlineImage = (tokens: readonly Token[]): boolean =>
  tokens.some(
    (token) =>
      token.type === "image" ||
      ("tokens" in token &&
        token.tokens !== undefined &&
        hasInlineImage(token.tokens)),
  );

const inlineText = (tokens: readonly Token[]): string =>
  tokens
    .map((token) => {
      switch (token.type) {
        case "text":
          return token.tokens === undefined
            ? token.text
            : inlineText(token.tokens);
        case "escape":
        case "codespan":
          return token.text;
        case "strong":
        case "em":
        case "del":
        case "link":
          return inlineText(inlineTokens(token));
        case "image":
          return "";
        case "br":
          return "\n";
        case "html": {
          const html = token.text;
          if (/^<br\s*\/?\s*>$/iu.test(html)) return "\n";
          if (/^<\/?(?:u|sup|sub)>$/iu.test(html)) return "";
          throw new Error(`Unsupported inline Markdown HTML: ${html}`);
        }
        default:
          throw new Error(`Unsupported inline Markdown token: ${token.type}`);
      }
    })
    .join("");

const tokenText = (token: Token): string => {
  switch (token.type) {
    case "paragraph":
    case "heading":
      return inlineText(inlineTokens(token));
    case "text":
      return inlineText(token.tokens === undefined ? [token] : token.tokens);
    case "code":
      return token.text;
    default:
      throw new Error(`Markdown token ${token.type} has no inline text`);
  }
};

const suffixView = (
  rendered: string,
  expected: MarkdownExpectedView,
  kind: BlockView["kind"],
  headingLevel?: number,
): BlockView => {
  const plain = matchNoteReferences(rendered, expected.text);
  if (
    expected.kind === "listItem" &&
    expected.text.length === 0 &&
    plain.trim() === expected.number
  )
    return view("", "listItem", undefined, expected.number);
  // A heading has no Markdown bullet syntax: a bulleted one writes its glyph.
  const headingLabel =
    expected.number === BULLET ? expected.bulletGlyph : expected.number;
  if (
    kind === "heading" &&
    expected.kind === "heading" &&
    expected.text.length === 0 &&
    headingLabel !== undefined &&
    plain.trim() === headingLabel
  )
    return view("", "heading", headingLevel, expected.number);
  const suffix =
    expected.text.length > 0 && plain.endsWith(expected.text)
      ? expected.text
      : plain;
  const prefix =
    suffix === plain ? "" : plain.slice(0, plain.length - suffix.length);
  // A label with words (`Box 1.`, `Article I.`) has no Markdown list syntax:
  // the exporter writes it as text before the item's own, as the reader
  // shows it.
  const marker =
    expected.kind === "listItem" &&
    expected.number !== undefined &&
    expected.number !== BULLET &&
    prefix.trim() === expected.number
      ? expected.number
      : LIST_MARKER.exec(prefix)?.groups?.["marker"];
  if (
    kind === "paragraph" &&
    expected.kind === "listItem" &&
    marker !== undefined
  ) {
    return view(
      suffix,
      "listItem",
      undefined,
      expected.number === BULLET ? BULLET : marker,
    );
  }
  const headingMarker = kind === "heading" ? prefix.trim() : undefined;
  let number =
    headingMarker === undefined || headingMarker.length === 0
      ? undefined
      : headingMarker;
  if (number !== undefined && expected.number === BULLET) number = BULLET;
  return view(suffix.trim(), kind, headingLevel, number);
};

const withoutNoteTrailer = (markdown: string): string => {
  // The exporter appends one single-line definition per referenced note.
  // Marked does not recognize footnote definitions, so separate this known
  // trailer before lexing; ordinary extra body blocks must still be counted.
  const boundary = markdown.lastIndexOf("\n\n");
  if (boundary < 0) return markdown;
  const trailer = markdown.slice(boundary + 2);
  const definition = /^(?<marker>\[\^e?\d+\]):[^\n]*$/u;
  if (!definition.test(trailer.split("\n").at(0) ?? "")) return markdown;
  const body = markdown.slice(0, boundary);
  const references = new Set(body.match(/(?<!\\)\[\^e?\d+\]/gu) ?? []);
  const seen = new Set<string>();
  for (const line of trailer.split("\n")) {
    const marker = definition.exec(line)?.groups?.["marker"];
    if (marker === undefined || !references.has(marker) || seen.has(marker)) {
      throw new Error(
        "Markdown contains malformed or unreferenced note definitions",
      );
    }
    seen.add(marker);
  }
  if (seen.size !== references.size) {
    throw new Error("Markdown is missing a referenced note definition");
  }
  return body;
};

const isListTextToken = ({ type }: Token) =>
  type === "text" || type === "paragraph";

/** The exporter inserts one blank line before a nested list item. */
const isNestedListSeparator = (
  tokens: readonly Token[],
  index: number,
): boolean => {
  const separator = tokens.at(index);
  const previous = tokens.at(index - 1);
  const next = tokens.at(index + 1);
  if (
    index === 0 ||
    separator?.type !== "space" ||
    separator.raw !== "\n\n" ||
    previous === undefined ||
    !isListTextToken(previous) ||
    next?.type !== "list"
  ) {
    return false;
  }
  return true;
};

/**
 * An item with no words writes its marker alone on a line, so a nested list
 * starts on the next one (`-\n  - Child`); marked reads that line end as a
 * `space` token before the nested list.
 */
const isEmptyMarkerLine = (tokens: readonly Token[], index: number): boolean =>
  index === 0 &&
  tokens.at(0)?.type === "space" &&
  tokens.at(0)?.raw === "\n" &&
  tokens.at(1)?.type === "list";

type MarkdownExpectedView = BlockView & {
  /** Source paragraphs occupying one Markdown table cell. */
  cellParagraphs?: BlockView[];
  /** The glyph a bulleted block shows (its `number` reads `BULLET`). */
  bulletGlyph?: string;
};

/**
 * A rendered cell line that opens with its paragraph's label, as the source
 * view writes it: a bullet's marker left out, any other label with one blank
 * before the words. Undefined where the line does not open with the label.
 */
const withoutLabelBlanks = (
  line: string,
  { number }: BlockView,
): string | undefined => {
  if (number === undefined) return undefined;
  const marker = number === BULLET ? "-" : number;
  if (!line.startsWith(marker)) return undefined;
  const words = line.slice(marker.length);
  if (words !== "" && !/^[ \t]/u.test(words)) return undefined;
  return [number === BULLET ? "" : number, words.trimStart()]
    .filter((part) => part !== "")
    .join(" ");
};

const markdownCellText = (
  text: string,
  expected: MarkdownExpectedView,
): string =>
  withoutParagraphEdges(
    text.trim().split("\n"),
    expected.cellParagraphs ?? [expected],
  );

/**
 * A cell's lines with each source paragraph's edge blanks taken off: every
 * paragraph is compared without them (see contentView), and in a cell they
 * are line edges inside one Markdown block. A label opens its paragraph's
 * first line, so the blanks between the two are an edge of the words.
 */
const withoutParagraphEdges = (
  lines: string[],
  paragraphs: readonly BlockView[],
): string => {
  let offset = 0;
  for (const paragraph of paragraphs) {
    const count = paragraph.text.split("\n").length;
    const first = lines.at(offset)?.trimStart();
    if (first !== undefined)
      lines[offset] = withoutLabelBlanks(first, paragraph) ?? first;
    const last = lines.at(offset + count - 1);
    if (last !== undefined) lines[offset + count - 1] = last.trimEnd();
    offset += count;
  }
  return lines.join("\n");
};

/**
 * `docxToMarkdown` → views, matched against the texts the content reader
 * reports (a Markdown line carries no block boundary of its own). Pipe-table
 * rows yield one view per cell.
 */
export const markdownViews = (
  markdown: string,
  expectedViews: readonly MarkdownExpectedView[],
): BlockView[] => {
  const views: BlockView[] = [];
  const tokens = marked.lexer(withoutNoteTrailer(markdown));
  let cursor = 0;
  const nextExpected = (): MarkdownExpectedView => {
    const expected = expectedViews.at(cursor);
    if (!expected)
      throw new Error(
        "Markdown contains more text blocks than the source reader",
      );
    cursor += 1;
    return expected;
  };
  // CommonMark combines consecutive custom markers such as `(1)` and `a.`
  // into one paragraph. Split only where the already-rendered prefix equals
  // the current source text; a source hard break must stay inside that block.
  const appendParagraphs = (
    rendered: string,
    initial: { kind: "paragraph" | "listItem"; number?: string },
  ): void => {
    let remaining = rendered;
    let kind = initial.kind;
    let number = initial.number;
    while (true) {
      const expected = nextExpected();
      let boundary: number | undefined;
      if (
        expected.kind === "listItem" &&
        expectedViews.at(cursor)?.kind === "listItem"
      ) {
        for (const marker of remaining.matchAll(
          /\n(?=[ \t]*\S+?[.)](?:[ \t]+|\n|$))/gu,
        )) {
          const candidate = suffixView(
            remaining.slice(0, marker.index),
            expected,
            kind,
          );
          if (
            candidate.kind === "listItem" &&
            candidate.text === expected.text
          ) {
            boundary = marker.index;
            break;
          }
        }
      }
      const actual = suffixView(
        boundary === undefined ? remaining : remaining.slice(0, boundary),
        expected,
        kind,
      );
      const emitted =
        number === undefined
          ? actual
          : view(actual.text, "listItem", undefined, number);
      if (
        !isFolioAIContentBlock(expected) &&
        expected.kind === "listItem" &&
        (isFolioAIContentBlock(emitted) ||
          emitted.kind !== "listItem" ||
          emitted.number !== expected.number)
      ) {
        throw new Error(
          "Markdown empty list marker differs from the source reader",
        );
      }
      views.push(emitted);
      if (boundary === undefined) return;
      remaining = remaining.slice(boundary + 1);
      kind = "paragraph";
      number = undefined;
    }
  };
  const walk = (token: Token): void => {
    switch (token.type) {
      case "space":
      case "def":
        return;
      case "heading": {
        const rendered = tokenText(token);
        // An image has no block text, even when the heading preserves it.
        if (
          !isFolioAIContentBlock({ text: rendered }) &&
          hasInlineImage(inlineTokens(token))
        )
          return;
        const expected = nextExpected();
        views.push(suffixView(rendered, expected, "heading", token.depth));
        return;
      }
      case "paragraph": {
        const rendered = tokenText(token);
        if (!isFolioAIContentBlock({ text: rendered })) return;
        appendParagraphs(rendered, { kind: "paragraph" });
        return;
      }
      case "list": {
        for (const item of token.items) {
          const marker = /^\s*(?<number>\d+[.)])(?:\s+|$)/u.exec(item.raw)
            ?.groups?.["number"];
          if (token.ordered && marker === undefined) {
            throw new Error(
              "Ordered Markdown list item has no rendered number",
            );
          }
          const number = token.ordered ? marker : BULLET;
          if (!item.tokens.some(isListTextToken)) {
            appendParagraphs("", {
              kind: "listItem",
              ...(number === undefined ? {} : { number }),
            });
          }
          for (const [index, child] of item.tokens.entries()) {
            if (
              isNestedListSeparator(item.tokens, index) ||
              isEmptyMarkerLine(item.tokens, index)
            )
              continue;
            if (child.type === "list") {
              walk(child);
              continue;
            }
            if (child.type !== "text" && child.type !== "paragraph") {
              throw new Error(
                `Unsupported list item Markdown token: ${child.type}`,
              );
            }
            const text = tokenText(child);
            appendParagraphs(text, {
              kind: "listItem",
              ...(number === undefined ? {} : { number }),
            });
          }
        }
        return;
      }
      case "table": {
        for (const cell of [...token.header, ...token.rows.flat()]) {
          const text = inlineText(cell.tokens);
          if (text.length === 0) continue;
          const expected = nextExpected();
          const comparableText = markdownCellText(text, expected);
          views.push(view(comparableText, "paragraph", undefined, undefined));
        }
        return;
      }
      case "code": {
        const expected = nextExpected();
        views.push(view(token.text, "paragraph", undefined, undefined));
        if (expected.text.length === 0)
          throw new Error("Code block has no source paragraph");
        return;
      }
      case "hr":
      case "blockquote":
        throw new Error(`Unsupported structural Markdown token: ${token.type}`);
      case "html": {
        if (!token.block || !/<table(?:\s|>)/iu.test(token.text)) {
          throw new Error("Unsupported structural Markdown token: html");
        }
        for (const tableView of htmlTableViews(token.text)) {
          if (tableView.text.length === 0) {
            views.push(tableView);
            continue;
          }
          const expected = nextExpected();
          views.push({
            ...tableView,
            text: markdownCellText(tableView.text, expected),
          });
        }
        return;
      }
      default:
        throw new Error(`Unsupported block Markdown token: ${token.type}`);
    }
  };
  tokens.forEach(walk);
  if (cursor !== expectedViews.length) {
    throw new Error(
      "Markdown contains fewer text blocks than the source reader",
    );
  }
  return views;
};

/** Table cells are plain text in Markdown, whatever the cell paragraph is. */
const markdownComparable = (block: BlockView, inTable: boolean): BlockView =>
  inTable
    ? view(
        block.number === undefined || block.number === BULLET
          ? block.text
          : // A label with no words after it keeps no trailing blank.
            [block.number, block.text].filter((part) => part !== "").join(" "),
        "paragraph",
        undefined,
        undefined,
      )
    : block;

/** Markdown joins a cell's paragraphs with hard breaks; other readers keep them apart. */
const markdownSourceViews = (
  blocks: readonly ContentBlock[],
  numberingFormats: ReadonlyMap<string, string>,
) => {
  const expected: MarkdownExpectedView[] = [];
  let previous: ContentBlock["table"];
  for (const block of blocks) {
    const paragraph = contentView(block, numberingFormats);
    // A numbered block with no words still shows its number, which the
    // exporter writes: a list item's marker, a numbered heading's label.
    if (
      !isFolioAIContentBlock(paragraph) &&
      !(
        (paragraph.kind === "listItem" || paragraph.kind === "heading") &&
        paragraph.number !== undefined
      )
    )
      continue;
    const table = block.table;
    const last = expected.at(-1);
    const comparable = markdownComparable(paragraph, table !== undefined);
    if (
      table !== undefined &&
      previous !== undefined &&
      table.tableIndex === previous.tableIndex &&
      table.rowIndex === previous.rowIndex &&
      table.cellIndex === previous.cellIndex &&
      last?.cellParagraphs !== undefined
    ) {
      last.text += `\n${comparable.text}`;
      last.cellParagraphs.push(paragraph);
    } else if (table !== undefined) {
      expected.push({ ...comparable, cellParagraphs: [paragraph] });
    } else if (
      paragraph.number === BULLET &&
      block.displayLabel !== undefined
    ) {
      expected.push({ ...paragraph, bulletGlyph: block.displayLabel });
    } else {
      expected.push(paragraph);
    }
    previous = table;
  }
  return {
    expected,
    comparable: expected
      .map(
        ({ cellParagraphs: _source, bulletGlyph: _glyph, ...block }) => block,
      )
      .filter(isFolioAIContentBlock),
  };
};

type LabelFields = {
  displayLabel?: string;
  headingLevel?: number;
  statedNumbering: Record<string, unknown>;
  listReference?: { numId: number; level: number };
};

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

/** The label fields a block or row carries, without the absent ones. */
export const labelFields = (source: Record<string, unknown>): LabelFields => {
  const statedNumbering = source["statedNumbering"];
  if (
    !isRecord(statedNumbering) ||
    typeof statedNumbering["kind"] !== "string"
  ) {
    throw new Error("Reader block is missing statedNumbering");
  }
  const fields: LabelFields = { statedNumbering };
  if (typeof source["displayLabel"] === "string")
    fields.displayLabel = source["displayLabel"];
  if (typeof source["headingLevel"] === "number")
    fields.headingLevel = source["headingLevel"];
  const listReference = source["listReference"];
  if (listReference !== undefined) {
    if (
      !isRecord(listReference) ||
      typeof listReference["numId"] !== "number" ||
      typeof listReference["level"] !== "number"
    ) {
      throw new Error("Reader block has an invalid listReference");
    }
    fields.listReference = {
      numId: listReference["numId"],
      level: listReference["level"],
    };
  }
  return fields;
};

export type ReaderViews = {
  getContent: BlockView[];
  snapshot: BlockView[];
  readDocument: BlockView[];
  /** `getContent()` of the package with every change accepted, as Markdown can express it. */
  getContentAsMarkdown: BlockView[];
  markdown: BlockView[];
  /** `read_document` rows, raw, for the fields a view does not carry. */
  rows: Record<string, unknown>[];
  /** `getContent()` ids, in order. */
  ids: string[];
  /** `getContent()`'s own label fields, which `read_document` rows restate. */
  labels: LabelFields[];
};

export const MARKDOWN_READ_OPTIONS = {
  annotations: "strip",
  trackedChanges: "clean",
  comments: "strip",
  footnotes: "keep",
} as const;

/** Read one package through every reader. */
export const readAll = async (bytes: Uint8Array): Promise<ReaderViews> => {
  const reviewer = await openReviewer(bytes);
  const numberingFormats = new Map(
    reviewer
      .readNumberingDefinitions()
      .map(
        ({ numId, level, format }) => [`${numId}:${level}`, format] as const,
      ),
  );
  const bodyContent = paragraphBlocks(reviewer.getContent());
  const content = bodyContent.filter(isFolioAIContentBlock);
  const bridge = createReviewerBridge(reviewer);
  const snapshot = paragraphBlocks(bridge.snapshot().blocks).filter(
    isFolioAIContentBlock,
  );
  const read = executeFolioToolCallUntyped("read_document", {}, bridge, {});
  if (!read.ok) {
    throw new Error(`read_document failed: ${read.error}`);
  }
  const rows = read.result as Record<string, unknown>[];
  const markdown = await docxToMarkdown(
    toArrayBuffer(bytes),
    MARKDOWN_READ_OPTIONS,
  );
  const contentViews = content.map((block) =>
    contentView(block, numberingFormats),
  );
  // Clean Markdown shows every change accepted, structure included (a
  // deleted paragraph mark joins two paragraphs); the readers above show the
  // markup. Markdown is compared with the reviewer's accepted view.
  let accepted = bodyContent;
  if (reviewer.getChanges().length > 0) {
    const final = reviewer.readReviewedStory({ view: "final" });
    if (final === null) throw new Error("The body has no accepted view");
    accepted = paragraphBlocks(final.snapshot.blocks);
  }
  // `docxToMarkdown` writes no text-box paragraph the block readers list
  // (MARKDOWN_DROPS_TEXT_BOX, pinned in known-issues.test.ts); the rest of
  // the document is still compared. Drop this once that finding is fixed.
  // Acceptance keeps a paragraph's id, so the markup's text boxes name them.
  const boxed = featureIndex(reviewer).inTextBox;
  accepted = accepted.filter((block) => !boxed.has(block.id));
  const markdownSource = markdownSourceViews(accepted, numberingFormats);
  return {
    getContent: contentViews,
    snapshot: snapshot.map((block) => contentView(block, numberingFormats)),
    readDocument: rows.map((row) =>
      view(
        String(row["text"]).trim(),
        asKind(String(row["kind"])),
        undefined,
        undefined,
      ),
    ),
    getContentAsMarkdown: markdownSource.comparable,
    markdown: markdownViews(
      markdown,
      // Empty list markers are structure the exporter preserves. Account for
      // them before applying the same content filter as the source readers.
      markdownSource.expected,
    ).filter(isFolioAIContentBlock),
    rows,
    ids: content.map(({ id }) => id),
    labels: content.map((block) =>
      labelFields({
        statedNumbering: block.statedNumbering,
        ...(block.displayLabel === undefined
          ? {}
          : { displayLabel: block.displayLabel }),
        ...(block.headingLevel === undefined
          ? {}
          : { headingLevel: block.headingLevel }),
        ...(block.listReference === undefined
          ? {}
          : { listReference: block.listReference }),
      }),
    ),
  };
};
