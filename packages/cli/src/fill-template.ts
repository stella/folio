/**
 * `folio fill`: author a document from a template and structured content.
 * The template keeps its sections, headers, footers, styles, numbering, and
 * the body blocks the caller keeps (the front matter, and optionally a
 * trailing block such as a signature); everything between is replaced, in
 * one direct write, by the content, given as Markdown or as a block list and
 * styled through a map from content constructs to the template's paragraph
 * styles and numbering. Fields then fill `{{name}}` placeholders, and exact
 * text replacements apply, in every story.
 */

import { panic, Result } from "better-result";
import { readFile } from "node:fs/promises";
import path from "node:path";

import {
  type BlockContent,
  compileMarkdownToContent,
  type ParagraphContent,
} from "@stll/docx-core";
import { isNumberingReference } from "@stll/docx-core/model";
import { SEQUENCE_CHILDREN } from "@stll/docx-core/schema";
import { parseXml } from "@stll/folio-core/docx/xmlParser";
import { FolioDocxReviewer } from "@stll/folio-core/server";
import { sliceText } from "@stll/folio-core/utils/sliceText";

import { cliError, FOLIO_CLI_ERROR_CODES, type FolioCliError } from "./errors";
import { maxOf, minOf } from "./extremes";
import {
  EMU_PER_CM,
  fitImage,
  IMAGE_CONTENT_TYPES,
  type ImageMedia,
  imageMediaOf,
  inlineDrawing,
} from "./fill-image";
import {
  type CellFont,
  cellFontOf,
  type ColumnNeed,
  DEFAULT_CELL_MARGIN,
  fitTableColumns,
  lineCount,
  lineWidth,
  longestUnbrokenWord,
  measureCell,
  type MeasuredLine,
  MIN_CELL_MARGIN,
  overRunLook,
  type RunLook,
  runLookIn,
  styleRunLook,
  type TableRegion,
  tableRegionRunLook,
  tableStyleCellMargin,
  type ThemeFonts,
  themeFontsOf,
} from "./fill-table-fit";
import {
  attributeNamespace,
  childElements,
  cloneElement,
  createWElement,
  ensureWChild,
  insertChildInOrder,
  isW,
  localNameOf,
  mainDocumentPart,
  type OoxmlPackage,
  RELATIONSHIP_TYPES,
  setWAttribute,
  storyParts,
  STYLE_CHILDREN,
  walkElements,
  wAttribute,
  WORDPROCESSINGML,
  type XmlElement,
} from "./ooxml-package";
import { paragraphText, replaceParagraphText } from "./paragraph-text";
import { isLanguageTag, markLanguage } from "./proofing-language";
import { dropRunHighlight } from "./run-highlight";

/** The content constructs a style map can style. */
export const CONTENT_CONSTRUCTS: readonly [
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "paragraph",
  "numberedParagraph",
  "list",
  "quote",
  "table",
  "tableText",
  "footnoteText",
  "footnoteReference",
  "image",
  "caption",
  "tableHeader",
] = [
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "paragraph",
  "numberedParagraph",
  "list",
  "quote",
  "table",
  "tableText",
  "footnoteText",
  "footnoteReference",
  "image",
  "caption",
  "tableHeader",
] as const;

type Construct = (typeof CONTENT_CONSTRUCTS)[number];

/** The type of style each construct maps to. */
const STYLE_KINDS = {
  h1: "paragraph",
  h2: "paragraph",
  h3: "paragraph",
  h4: "paragraph",
  h5: "paragraph",
  h6: "paragraph",
  paragraph: "paragraph",
  numberedParagraph: "paragraph",
  list: "paragraph",
  quote: "paragraph",
  table: "table",
  tableText: "paragraph",
  footnoteText: "paragraph",
  footnoteReference: "character",
  image: "paragraph",
  caption: "paragraph",
  tableHeader: "paragraph",
} as const satisfies Record<Construct, "paragraph" | "character" | "table">;

const HEADING_CONSTRUCTS = ["h1", "h2", "h3", "h4", "h5", "h6"] as const;

/**
 * Direct run formatting. A value of `false` cancels what a construct's
 * default turns on.
 */
type RunFormat = {
  bold?: boolean;
  italic?: boolean;
  smallCaps?: boolean;
  caps?: boolean;
  underline?: boolean;
  superscript?: boolean;
  subscript?: boolean;
};

/** The run formats, in the order `CT_RPr` places their elements. */
const RUN_FORMATS = [
  ["bold", "b"],
  ["italic", "i"],
  ["caps", "caps"],
  ["smallCaps", "smallCaps"],
  ["underline", "u"],
  ["superscript", "vertAlign"],
  ["subscript", "vertAlign"],
] as const satisfies readonly (readonly [keyof RunFormat, string])[];

/**
 * How one construct is styled: a paragraph (or table) style, numbering, and
 * direct run formatting for its text and paragraph mark.
 */
type ConstructStyle = {
  style?: string;
  numId?: number;
  level?: number;
  run?: RunFormat;
};

/** What a cross-reference shows of the paragraph it names. */
export const REFERENCE_FORMATS: readonly ["fullNumber", "number", "text"] = [
  "fullNumber",
  "number",
  "text",
] as const;

type ReferenceFormat = (typeof REFERENCE_FORMATS)[number];

type TextRun = { kind: "text"; text: string } & RunFormat;

/** A cross-reference to a bookmarked block or footnote. */
type ReferenceRun = {
  kind: "ref";
  target: string;
  /** Absent for a footnote target, which shows its number. */
  format?: ReferenceFormat;
} & RunFormat;

/** What a footnote holds: text and cross-references, no nested notes. */
type NoteInline = TextRun | ReferenceRun;

type FootnoteRun = {
  kind: "footnote";
  runs: NoteInline[];
  /** The name a cross-reference uses for the footnote's number. */
  bookmark?: string;
};

type InlineRun = TextRun | ReferenceRun | FootnoteRun;

/** Paragraph alignments a block can state. */
const PARAGRAPH_ALIGNMENTS = ["left", "center", "right", "justify"] as const;

type ParagraphAlignment = (typeof PARAGRAPH_ALIGNMENTS)[number];

/** Direct paragraph formatting a text block states over its style. */
type ParagraphLayout = {
  /** Space before the paragraph, in points. */
  spaceBeforePt?: number;
  /** Space after the paragraph, in points. */
  spaceAfterPt?: number;
  align?: ParagraphAlignment;
  /** Keep the paragraph on the page of the next one (`w:keepNext`). */
  keepNext?: boolean;
  /** Keep the paragraph's lines on one page (`w:keepLines`). */
  keepLines?: boolean;
};

/** What a non-table block can carry besides its runs. */
type BlockExtras = {
  /** The name cross-references use for this block. */
  bookmark?: string;
  /** Start the block's list level over at its first number. */
  restart?: boolean;
  layout?: ParagraphLayout;
};

/** One block of content, whatever form it arrived in. */
type ContentBlock =
  | ({ type: "heading"; level: number; runs: InlineRun[] } & BlockExtras)
  | ({
      type: "paragraph" | "numberedParagraph" | "quote";
      runs: InlineRun[];
      style?: string;
      /** Numbering the block states; `numId` 0 turns its style's off. */
      numbering?: { numId: number; level: number };
    } & BlockExtras)
  | ({
      type: "list";
      ordered: boolean;
      level: number;
      runs: InlineRun[];
    } & BlockExtras)
  | {
      type: "image";
      /** The file, resolved to an absolute path. */
      path: string;
      /** The requested width, in centimetres. */
      widthCm?: number;
      style?: string;
      alt: string;
      caption?: InlineRun[];
    }
  | {
      type: "table";
      rows: InlineRun[][][];
      header: boolean;
      /** Relative column widths, when the content states them. */
      widths?: readonly number[];
      /** The indent from the margin, in centimetres. */
      indentCm?: number;
      /** Space after the table, in points. */
      spaceAfterPt?: number;
    };

export type FillReport = {
  /** Body blocks kept from the template: before the content, and after it. */
  kept: { front: number; tail: number };
  /** Template body blocks the content replaced. */
  removed: number;
  /** Body blocks the content added. */
  inserted: number;
  /** How many placeholders or texts each field and replacement filled. */
  fields: Record<string, number>;
  /** Runs whose highlighting `unhighlight` removed, when it was given. */
  unhighlighted?: number;
  warnings: string[];
};

const PARAGRAPH_PROPERTIES = SEQUENCE_CHILDREN["paragraph-properties"];
const RUN_PROPERTIES = SEQUENCE_CHILDREN["run-properties"];
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const STRICT_WORDPROCESSINGML =
  "http://purl.oclc.org/ooxml/wordprocessingml/main";
/** Text width when the final section states no page size: A4 with 1 in margins. */
const DEFAULT_TEXT_WIDTH = 9026;
/** Font size, in half-points, when the template states none. */
const DEFAULT_FONT_HALF_POINTS = 22;
/** Text height when the final section states no page size: A4 with 1 in margins. */
const DEFAULT_TEXT_HEIGHT = 13_958;
/** A row this share of the page high or lower is kept on one page. */
const UNSPLIT_ROW_SHARE = 1 / 3;
/** Single line spacing as a multiple of the font size, as common faces set it. */
const SINGLE_LINE = 1.15;
const TWIPS_PER_CM = 1440 / 2.54;
/** Body blocks a missing front matter boundary's hint lists. */
const FRONT_MATTER_SHOWN = 5;
/** Characters of each block's text the hint shows. */
const HINT_TEXT_GRAPHEMES = 60;
/** Space after a table when the template's normal style states none: 6 pt. */
const DEFAULT_SPACE_AFTER_TABLE = 120;
const MAX_PARAGRAPH_ID = 0x7f_ff_ff_ff;
const FIRST_PARAGRAPH_ID = 0x10_00_00_00;

const invalidInput = (message: string, hint?: string): FolioCliError =>
  cliError({ code: FOLIO_CLI_ERROR_CODES.invalidInput, message, hint });

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isConstruct = (value: string): value is Construct =>
  CONTENT_CONSTRUCTS.some((construct) => construct === value);

// --- arguments -----------------------------------------------------------------

const stringMap = (
  value: unknown,
  name: string,
): Result<ReadonlyMap<string, string>, FolioCliError> => {
  if (value === undefined) return Result.ok(new Map());
  if (!isRecord(value))
    return Result.err(invalidInput(`${name} must be an object of strings.`));
  const map = new Map<string, string>();
  for (const [key, entry] of Object.entries(value)) {
    if (typeof entry !== "string" || key === "")
      return Result.err(invalidInput(`${name}.${key} must be a string value.`));
    map.set(key, entry);
  }
  return Result.ok(map);
};

const styleMap = (
  value: unknown,
): Result<ReadonlyMap<Construct, ConstructStyle>, FolioCliError> => {
  if (value === undefined) return Result.ok(new Map());
  if (!isRecord(value))
    return Result.err(invalidInput("styles must be an object."));
  const map = new Map<Construct, ConstructStyle>();
  for (const [key, entry] of Object.entries(value)) {
    if (!isConstruct(key)) {
      return Result.err(
        invalidInput(
          `styles names ${JSON.stringify(key)}; expected ${CONTENT_CONSTRUCTS.join(", ")}.`,
        ),
      );
    }
    if (typeof entry === "string") {
      map.set(key, { style: entry });
      continue;
    }
    if (!isRecord(entry))
      return Result.err(
        invalidInput(`styles.${key} must be a style id or an object.`),
      );
    const { style, numId, level, run } = entry;
    if (
      (style !== undefined && typeof style !== "string") ||
      (numId !== undefined && !Number.isInteger(numId)) ||
      (level !== undefined && !Number.isInteger(level)) ||
      (run !== undefined && !isRecord(run))
    ) {
      return Result.err(
        invalidInput(
          `styles.${key} takes { style?: string, numId?: integer, level?: integer, run?: { bold?, italic?, smallCaps?, caps?, underline?, superscript?, subscript? } }.`,
        ),
      );
    }
    const format = isRecord(run)
      ? runFormatFrom(run, `styles.${key}.run`)
      : Result.ok({});
    if (format.isErr()) return Result.err(format.error);
    map.set(key, {
      ...(typeof style === "string" && { style }),
      ...(typeof numId === "number" && { numId }),
      ...(typeof level === "number" && { level }),
      ...(isRecord(run) && { run: format.value }),
    });
  }
  return Result.ok(map);
};

const RUN_SHAPE =
  "a string, { text, bold?, italic? }, { ref, format?, bold?, italic? }, or { footnote, bookmark? }";

const isReferenceFormat = (value: unknown): value is ReferenceFormat =>
  REFERENCE_FORMATS.some((format) => format === value);

/** The run formatting a record states; a non-boolean value is refused. */
const runFormatFrom = (
  run: Record<string, unknown>,
  where: string,
): Result<RunFormat, FolioCliError> => {
  const format: RunFormat = {};
  for (const [key] of RUN_FORMATS) {
    const value = run[key];
    if (value === undefined) continue;
    if (typeof value !== "boolean")
      return Result.err(
        invalidInput(`${where}: ${key} must be true or false.`),
      );
    format[key] = value;
  }
  if (format.superscript === true && format.subscript === true)
    return Result.err(
      invalidInput(`${where}: a run is superscript or subscript, not both.`),
    );
  return Result.ok(format);
};

/** One run that is not a footnote: text or a cross-reference. */
const noteInlineFrom = (
  run: unknown,
  where: string,
): Result<NoteInline | null, FolioCliError> => {
  if (typeof run === "string") return Result.ok({ kind: "text", text: run });
  if (!isRecord(run))
    return Result.err(invalidInput(`${where}: each run is ${RUN_SHAPE}.`));
  const format = runFormatFrom(run, where);
  if (format.isErr()) return Result.err(format.error);
  if (typeof run["text"] === "string")
    return Result.ok({ kind: "text", text: run["text"], ...format.value });
  const { ref, format: shows } = run;
  if (ref === undefined) return Result.ok(null);
  if (typeof ref !== "string" || ref === "")
    return Result.err(invalidInput(`${where}: ref names a bookmark.`));
  if (shows !== undefined && !isReferenceFormat(shows)) {
    return Result.err(
      invalidInput(`${where}: format must be ${REFERENCE_FORMATS.join(", ")}.`),
    );
  }
  return Result.ok({
    kind: "ref",
    target: ref,
    ...(isReferenceFormat(shows) && { format: shows }),
    ...format.value,
  });
};

const bookmarkFrom = (
  value: unknown,
  where: string,
): Result<string | undefined, FolioCliError> => {
  if (value === undefined) return Result.ok(undefined);
  if (typeof value !== "string" || value === "")
    return Result.err(invalidInput(`${where}.bookmark must be a name.`));
  return Result.ok(value);
};

const runsFrom = (
  value: unknown,
  where: string,
): Result<InlineRun[], FolioCliError> => {
  if (typeof value === "string")
    return Result.ok([{ kind: "text", text: value }]);
  if (!Array.isArray(value))
    return Result.err(invalidInput(`${where} needs text or runs.`));
  const runs: InlineRun[] = [];
  for (const run of value) {
    const inline = noteInlineFrom(run, where);
    if (inline.isErr()) return Result.err(inline.error);
    if (inline.value !== null) {
      runs.push(inline.value);
      continue;
    }
    if (!isRecord(run) || run["footnote"] === undefined)
      return Result.err(invalidInput(`${where}: each run is ${RUN_SHAPE}.`));
    const note = noteRunsFrom(run["footnote"], `${where} footnote`);
    if (note.isErr()) return Result.err(note.error);
    const bookmark = bookmarkFrom(run["bookmark"], `${where} footnote`);
    if (bookmark.isErr()) return Result.err(bookmark.error);
    runs.push({
      kind: "footnote",
      runs: note.value,
      ...(bookmark.value !== undefined && { bookmark: bookmark.value }),
    });
  }
  return Result.ok(runs);
};

/** A footnote's runs: text and cross-references. */
const noteRunsFrom = (
  value: unknown,
  where: string,
): Result<NoteInline[], FolioCliError> => {
  if (typeof value === "string")
    return Result.ok([{ kind: "text", text: value }]);
  if (!Array.isArray(value))
    return Result.err(invalidInput(`${where} needs text or runs.`));
  const runs: NoteInline[] = [];
  for (const run of value) {
    const inline = noteInlineFrom(run, where);
    if (inline.isErr()) return Result.err(inline.error);
    if (inline.value === null)
      return Result.err(
        invalidInput(
          `${where}: a footnote holds text and cross-references, not another footnote.`,
        ),
      );
    runs.push(inline.value);
  }
  return Result.ok(runs);
};

/** A length in points, 0 or more. */
const pointsFrom = (
  value: unknown,
  where: string,
): Result<number | undefined, FolioCliError> => {
  if (value === undefined) return Result.ok(undefined);
  if (typeof value !== "number" || !Number.isFinite(value) || value < 0)
    return Result.err(invalidInput(`${where} must be points, 0 or more.`));
  return Result.ok(value);
};

const isParagraphAlignment = (value: unknown): value is ParagraphAlignment =>
  PARAGRAPH_ALIGNMENTS.some((alignment) => alignment === value);

/** The paragraph formatting a text block states, if any. */
const paragraphLayoutFrom = (
  block: Record<string, unknown>,
  where: string,
): Result<ParagraphLayout | undefined, FolioCliError> => {
  const { spaceBefore, spaceAfter, align, keepNext, keepLines } = block;
  const before = pointsFrom(spaceBefore, `${where}.spaceBefore`);
  if (before.isErr()) return Result.err(before.error);
  const after = pointsFrom(spaceAfter, `${where}.spaceAfter`);
  if (after.isErr()) return Result.err(after.error);
  if (align !== undefined && !isParagraphAlignment(align))
    return Result.err(
      invalidInput(
        `${where}.align must be ${PARAGRAPH_ALIGNMENTS.join(", ")}.`,
      ),
    );
  for (const [name, value] of [
    ["keepNext", keepNext],
    ["keepLines", keepLines],
  ] as const) {
    if (value !== undefined && typeof value !== "boolean")
      return Result.err(
        invalidInput(`${where}.${name} must be true or false.`),
      );
  }
  const layout: ParagraphLayout = {
    ...(before.value !== undefined && { spaceBeforePt: before.value }),
    ...(after.value !== undefined && { spaceAfterPt: after.value }),
    ...(isParagraphAlignment(align) && { align }),
    ...(typeof keepNext === "boolean" && { keepNext }),
    ...(typeof keepLines === "boolean" && { keepLines }),
  };
  return Result.ok(Object.keys(layout).length === 0 ? undefined : layout);
};

const BLOCK_TYPES = [
  "heading",
  "paragraph",
  "numberedParagraph",
  "quote",
  "bullet",
  "numbered",
  "table",
  "image",
] as const;

const isBlockType = (value: unknown): value is (typeof BLOCK_TYPES)[number] =>
  BLOCK_TYPES.some((type) => type === value);

const LAYOUT_KEYS = [
  "spaceBefore",
  "spaceAfter",
  "align",
  "keepNext",
  "keepLines",
] as const;
const TEXT_BLOCK_KEYS = [
  "type",
  "text",
  "runs",
  "level",
  "bookmark",
  "restart",
  ...LAYOUT_KEYS,
] as const;
const STYLED_BLOCK_KEYS = [...TEXT_BLOCK_KEYS, "style", "numId"] as const;

/** The properties each block type reads; anything else is reported. */
const BLOCK_KEYS = {
  heading: TEXT_BLOCK_KEYS,
  paragraph: STYLED_BLOCK_KEYS,
  numberedParagraph: STYLED_BLOCK_KEYS,
  quote: STYLED_BLOCK_KEYS,
  bullet: TEXT_BLOCK_KEYS,
  numbered: TEXT_BLOCK_KEYS,
  table: ["type", "rows", "header", "widths", "indent", "spaceAfter"],
  image: ["type", "path", "width", "style", "alt", "caption"],
} as const satisfies Record<(typeof BLOCK_TYPES)[number], readonly string[]>;

/** A paragraph style `defineStyles` adds to the template or changes in it. */
type StyleDefinition = {
  name?: string;
  basedOn?: string;
  next?: string;
  layout?: ParagraphLayout;
  run?: RunFormat;
  /** Font size, in points. */
  sizePt?: number;
};

const STYLE_DEFINITION_KEYS = [
  "name",
  "basedOn",
  "next",
  "run",
  ...LAYOUT_KEYS,
] as const;

const DEFINITION_SHAPE = `{ ${STYLE_DEFINITION_KEYS.join("?, ")}? } (run: { size? (pt), bold?, italic?, smallCaps?, caps?, underline?, superscript?, subscript? })`;

const styleDefinitionsFrom = (
  value: unknown,
): Result<ReadonlyMap<string, StyleDefinition>, FolioCliError> => {
  if (value === undefined) return Result.ok(new Map());
  if (!isRecord(value))
    return Result.err(
      invalidInput("defineStyles must be an object of style definitions."),
    );
  const definitions = new Map<string, StyleDefinition>();
  for (const [id, entry] of Object.entries(value)) {
    const where = `defineStyles.${id}`;
    if (id === "" || !isRecord(entry))
      return Result.err(invalidInput(`${where} takes ${DEFINITION_SHAPE}.`));
    const known: readonly string[] = STYLE_DEFINITION_KEYS;
    const unknown = Object.keys(entry).find((key) => !known.includes(key));
    if (unknown !== undefined)
      return Result.err(
        invalidInput(
          `${where} has no ${JSON.stringify(unknown)}; it takes ${DEFINITION_SHAPE}.`,
        ),
      );
    const { name, basedOn, next, run } = entry;
    for (const [key, given] of [
      ["name", name],
      ["basedOn", basedOn],
      ["next", next],
    ] as const) {
      if (given !== undefined && (typeof given !== "string" || given === ""))
        return Result.err(invalidInput(`${where}.${key} must be text.`));
    }
    if (run !== undefined && !isRecord(run))
      return Result.err(invalidInput(`${where}.run must be an object.`));
    const format = isRecord(run)
      ? runFormatFrom(run, `${where}.run`)
      : Result.ok({});
    if (format.isErr()) return Result.err(format.error);
    const size = isRecord(run) ? run["size"] : undefined;
    if (
      size !== undefined &&
      (typeof size !== "number" || !Number.isFinite(size) || size <= 0)
    )
      return Result.err(
        invalidInput(`${where}.run.size must be points, more than 0.`),
      );
    const layout = paragraphLayoutFrom(entry, where);
    if (layout.isErr()) return Result.err(layout.error);
    definitions.set(id, {
      ...(typeof name === "string" && { name }),
      ...(typeof basedOn === "string" && { basedOn }),
      ...(typeof next === "string" && { next }),
      ...(layout.value !== undefined && { layout: layout.value }),
      ...(Object.keys(format.value).length > 0 && { run: format.value }),
      ...(typeof size === "number" && { sizePt: size }),
    });
  }
  return Result.ok(definitions);
};

/** An image block: a PNG or JPEG file, its width, style, alt text and caption. */
const imageBlockFrom = (
  block: Record<string, unknown>,
  where: string,
): Result<Extract<ContentBlock, { type: "image" }>, FolioCliError> => {
  const { path: file, width, style, alt, caption } = block;
  if (typeof file !== "string" || file === "")
    return Result.err(
      invalidInput(`${where}.path must name a PNG or JPEG file.`),
    );
  if (
    width !== undefined &&
    (typeof width !== "number" || !Number.isFinite(width) || width <= 0)
  )
    return Result.err(
      invalidInput(`${where}.width must be a positive width in centimetres.`),
    );
  if (style !== undefined && typeof style !== "string")
    return Result.err(invalidInput(`${where}.style must be a style id.`));
  if (alt !== undefined && typeof alt !== "string")
    return Result.err(invalidInput(`${where}.alt must be text.`));
  let captionRuns: InlineRun[] | undefined;
  if (caption !== undefined) {
    const runs = runsFrom(caption, `${where}.caption`);
    if (runs.isErr()) return Result.err(runs.error);
    captionRuns = runs.value;
  }
  return Result.ok({
    type: "image",
    // A relative path is the caller's: the MCP server resolves it inside its roots first.
    path: path.resolve(file),
    ...(typeof width === "number" && { widthCm: width }),
    ...(typeof style === "string" && { style }),
    alt: typeof alt === "string" ? alt : "",
    ...(captionRuns !== undefined && { caption: captionRuns }),
  });
};

/** The JSON block list form of the content. */
const blocksFromList = (
  value: unknown,
  warnings: Set<string>,
): Result<ContentBlock[], FolioCliError> => {
  if (!Array.isArray(value))
    return Result.err(invalidInput("blocks must be a list."));
  const blocks: ContentBlock[] = [];
  for (const [index, block] of value.entries()) {
    const where = `blocks[${String(index)}]`;
    const type = isRecord(block) ? block["type"] : undefined;
    if (!isRecord(block) || !isBlockType(type)) {
      return Result.err(
        invalidInput(`${where} needs a type: ${BLOCK_TYPES.join(", ")}.`),
      );
    }
    const known: readonly string[] = BLOCK_KEYS[type];
    const unknown = Object.keys(block).filter((key) => !known.includes(key));
    if (unknown.length > 0) {
      warnings.add(
        `${where} (${type}) ignores ${unknown.map((key) => JSON.stringify(key)).join(", ")}; it takes ${known.filter((key) => key !== "type").join(", ")}.`,
      );
    }
    if (type === "image") {
      const image = imageBlockFrom(block, where);
      if (image.isErr()) return Result.err(image.error);
      blocks.push(image.value);
      continue;
    }
    if (type === "table") {
      const rows = block["rows"];
      if (!Array.isArray(rows) || rows.some((row) => !Array.isArray(row)))
        return Result.err(invalidInput(`${where}.rows must be rows of cells.`));
      const parsedRows: InlineRun[][][] = [];
      for (const row of rows) {
        const cells: InlineRun[][] = [];
        for (const cell of Array.isArray(row) ? row : []) {
          const runs = runsFrom(cell, `${where} cell`);
          if (runs.isErr()) return Result.err(runs.error);
          cells.push(runs.value);
        }
        parsedRows.push(cells);
      }
      const widths = block["widths"];
      if (
        widths !== undefined &&
        (!Array.isArray(widths) ||
          widths.some(
            (width) =>
              typeof width !== "number" ||
              !Number.isFinite(width) ||
              width <= 0,
          ))
      ) {
        return Result.err(
          invalidInput(`${where}.widths must be positive relative widths.`),
        );
      }
      const { indent } = block;
      if (
        indent !== undefined &&
        (typeof indent !== "number" || !Number.isFinite(indent) || indent < 0)
      )
        return Result.err(
          invalidInput(`${where}.indent must be centimetres, 0 or more.`),
        );
      const spaceAfter = pointsFrom(block["spaceAfter"], `${where}.spaceAfter`);
      if (spaceAfter.isErr()) return Result.err(spaceAfter.error);
      blocks.push({
        type: "table",
        rows: parsedRows,
        header: block["header"] === true,
        ...(Array.isArray(widths) && {
          widths: widths.filter((width) => typeof width === "number"),
        }),
        ...(typeof indent === "number" && { indentCm: indent }),
        ...(spaceAfter.value !== undefined && {
          spaceAfterPt: spaceAfter.value,
        }),
      });
      continue;
    }
    const runs = runsFrom(block["runs"] ?? block["text"], where);
    if (runs.isErr()) return Result.err(runs.error);
    const bookmark = bookmarkFrom(block["bookmark"], where);
    if (bookmark.isErr()) return Result.err(bookmark.error);
    const restart = block["restart"];
    if (restart !== undefined && restart !== true)
      return Result.err(invalidInput(`${where}.restart takes true.`));
    const layout = paragraphLayoutFrom(block, where);
    if (layout.isErr()) return Result.err(layout.error);
    const extras: BlockExtras = {
      ...(bookmark.value !== undefined && { bookmark: bookmark.value }),
      ...(restart === true && { restart: true }),
      ...(layout.value !== undefined && { layout: layout.value }),
    };
    const level = block["level"] ?? (type === "heading" ? 1 : 0);
    if (
      !Number.isInteger(level) ||
      typeof level !== "number" ||
      level < 0 ||
      level > 8
    )
      return Result.err(invalidInput(`${where}.level must be an integer.`));
    switch (type) {
      case "heading":
        if (level < 1 || level > 6)
          return Result.err(invalidInput(`${where}.level must be 1 to 6.`));
        blocks.push({ type, level, runs: runs.value, ...extras });
        break;
      case "bullet":
      case "numbered":
        blocks.push({
          type: "list",
          ordered: type === "numbered",
          level,
          runs: runs.value,
          ...extras,
        });
        break;
      default: {
        const { style, numId } = block;
        if (style !== undefined && typeof style !== "string")
          return Result.err(invalidInput(`${where}.style must be a style id.`));
        if (
          numId !== undefined &&
          (typeof numId !== "number" || !Number.isInteger(numId))
        )
          return Result.err(
            invalidInput(
              `${where}.numId must be a numbering instance, or 0 for none.`,
            ),
          );
        blocks.push({
          type,
          runs: runs.value,
          ...(typeof style === "string" && { style }),
          ...(typeof numId === "number" && { numbering: { numId, level } }),
          ...extras,
        });
      }
    }
  }
  return Result.ok(blocks);
};

/** Inline text runs of compiled Markdown, flattening links to their text. */
const textRunsOfContent = (content: readonly ParagraphContent[]): TextRun[] => {
  const runs: TextRun[] = [];
  for (const item of content) {
    if (item.type === "hyperlink") {
      runs.push(...textRunsOfContent(item.children));
      continue;
    }
    if (item.type !== "run") continue;
    const text = item.content
      .map((piece) => {
        switch (piece.type) {
          case "text":
            return piece.text;
          case "tab":
            return "\t";
          case "break":
            return "\n";
          default:
            return "";
        }
      })
      .join("");
    if (text === "") continue;
    runs.push({
      kind: "text",
      text,
      ...(item.formatting?.bold === true && { bold: true }),
      ...(item.formatting?.italic === true && { italic: true }),
    });
  }
  return runs;
};

/**
 * Markdown footnote references (`[^id]`) stand in the text compiled as a
 * private-use marker holding the definition's index, which survives the
 * Markdown compiler as plain text.
 */
const NOTE_MARKER = /\uE000(\d+)\uE001/gu;
const NOTE_DEFINITION = /^ {0,3}\[\^([^\]\s]+)\]:[ \t]?(.*)$/u;
const NOTE_REFERENCE = /\[\^([^\]\s]+)\](?!:)/gu;

type MarkdownNotes = {
  /** The Markdown with definitions removed and references marked. */
  markdown: string;
  /** Each referenced definition's text, by marker index. */
  notes: readonly string[];
};

/** Lift `[^id]: text` definitions out of Markdown and mark their references. */
const markdownNotes = (
  markdown: string,
): Result<MarkdownNotes, FolioCliError> => {
  const definitions = new Map<string, string[]>();
  const kept: string[] = [];
  let fence: string | null = null;
  let open: string[] | null = null;
  for (const line of markdown.split(/\r?\n/u)) {
    const opening = FENCE.exec(line)?.[1];
    if (fence !== null || opening !== undefined) {
      if (fence === null) fence = opening?.slice(0, 3) ?? null;
      else if (opening !== undefined && opening.startsWith(fence)) fence = null;
      open = null;
      kept.push(line);
      continue;
    }
    const definition = NOTE_DEFINITION.exec(line);
    if (definition !== null) {
      open = [definition[2] ?? ""];
      definitions.set(definition[1] ?? "", open);
      continue;
    }
    // An indented line continues the open definition.
    if (open !== null && /^(?: {2,}|\t)\S/u.test(line)) {
      open.push(line.trim());
      continue;
    }
    if (line.trim() !== "") open = null;
    kept.push(line);
  }
  const order: string[] = [];
  const missing = new Set<string>();
  const marked = kept.map((line) =>
    line.replaceAll(NOTE_REFERENCE, (whole, id: string) => {
      if (!definitions.has(id)) {
        missing.add(id);
        return whole;
      }
      order.push(id);
      return `\uE000${String(order.length - 1)}\uE001`;
    }),
  );
  if (missing.size > 0) {
    return Result.err(
      invalidInput(
        `Footnote ${[...missing].map((id) => `[^${id}]`).join(", ")} has no definition.`,
      ),
    );
  }
  return Result.ok({
    markdown: marked.join("\n"),
    notes: order.map((id) => (definitions.get(id) ?? []).join(" ")),
  });
};

/** The runs a Markdown footnote definition compiles to, paragraphs on their own lines. */
const noteRunsOfMarkdown = (text: string): NoteInline[] => {
  const runs: NoteInline[] = [];
  for (const block of compileMarkdownToContent(text).content) {
    if (block.type !== "paragraph") continue;
    if (runs.length > 0) runs.push({ kind: "text", text: "\n" });
    runs.push(...textRunsOfContent(block.content));
  }
  return runs;
};

/** Inline runs of compiled Markdown, with marked footnote references as notes. */
const runsOfContent = (
  content: readonly ParagraphContent[],
  notes: readonly string[],
): InlineRun[] =>
  textRunsOfContent(content).flatMap((run): InlineRun[] => {
    const pieces = run.text.split(NOTE_MARKER);
    if (pieces.length === 1) return [run];
    // split() with one capture group alternates text and marker indexes.
    return pieces.flatMap((piece, index): InlineRun[] => {
      if (index % 2 === 0) return piece === "" ? [] : [{ ...run, text: piece }];
      return [
        {
          kind: "footnote",
          runs: noteRunsOfMarkdown(notes[Number(piece)] ?? ""),
        },
      ];
    });
  });

const HEADING_STYLE = /^Heading([1-6])$/u;

const FENCE = /^ {0,3}(`{3,}|~{3,})/u;
const DELIMITER_ROW = /^ {0,3}\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$/u;

/**
 * The dash counts of each pipe table's delimiter row, in source order, for
 * tables whose columns differ in dashes (relative widths, as in pandoc).
 * Null for a table whose dashes are all equal.
 */
const delimiterWidths = (markdown: string): (number[] | null)[] => {
  const tables: (number[] | null)[] = [];
  let fence: string | null = null;
  let previous = "";
  for (const line of markdown.split(/\r?\n/u)) {
    const opening = FENCE.exec(line)?.[1];
    if (fence !== null) {
      if (opening !== undefined && opening.startsWith(fence)) fence = null;
      previous = "";
      continue;
    }
    if (opening !== undefined) {
      fence = opening.slice(0, 3);
      previous = "";
      continue;
    }
    if (DELIMITER_ROW.test(line) && previous.includes("|")) {
      const dashes = line
        .trim()
        .replace(/^\|/u, "")
        .replace(/\|$/u, "")
        .split("|")
        .map((cell) => cell.replaceAll(/[^-]/gu, "").length);
      tables.push(dashes.every((count) => count === dashes[0]) ? null : dashes);
    }
    previous = line;
  }
  return tables;
};

/** The Markdown form of the content, through folio's own Markdown compiler. */
const blocksFromMarkdown = (
  source: string,
): Result<ContentBlock[], FolioCliError> => {
  const lifted = markdownNotes(source);
  if (lifted.isErr()) return Result.err(lifted.error);
  const { markdown, notes } = lifted.value;
  const compiled = compileMarkdownToContent(markdown).content;
  const tableCount = compiled.filter((block) => block.type === "table").length;
  const declared = delimiterWidths(markdown);
  // Delimiter rows pair with tables only when the counts agree.
  const widthsFor = declared.length === tableCount ? declared : [];
  let tableIndex = 0;
  const toBlock = (block: BlockContent): ContentBlock | null => {
    if (block.type === "table") {
      const widths = widthsFor[tableIndex] ?? null;
      tableIndex += 1;
      const columns = maxOf(
        block.rows.map((row) => row.cells.length),
        0,
      );
      return {
        type: "table",
        header: true,
        ...(widths !== null && widths.length === columns && { widths }),
        rows: block.rows.map((row) =>
          row.cells.map((cell) =>
            cell.content.flatMap((inner) =>
              inner.type === "paragraph"
                ? runsOfContent(inner.content, notes)
                : [],
            ),
          ),
        ),
      };
    }
    if (block.type !== "paragraph") return null;
    const runs = runsOfContent(block.content, notes);
    const heading = HEADING_STYLE.exec(block.formatting?.styleId ?? "");
    if (heading?.[1] !== undefined)
      return { type: "heading", level: Number(heading[1]), runs };
    if (block.listRendering !== undefined) {
      return {
        type: "list",
        ordered: !block.listRendering.isBullet,
        level: block.listRendering.level,
        runs,
      };
    }
    if (block.formatting?.styleId === "Quote") return { type: "quote", runs };
    return { type: "paragraph", runs };
  };
  return Result.ok(
    compiled.flatMap((block) => {
      const converted = toBlock(block);
      return converted === null ? [] : [converted];
    }),
  );
};

// --- the template ------------------------------------------------------------------

type TemplateFacts = {
  paragraphStyles: ReadonlySet<string>;
  characterStyles: ReadonlySet<string>;
  tableStyles: ReadonlySet<string>;
  /** Style ids by type and lower-cased name, for built-in styles whose ids are localized. */
  styleIdsByName: ReadonlyMap<string, string>;
  numIds: ReadonlySet<number>;
  /** Each table style's paragraph alignment, indents and spacing, inherited ones included. */
  tableParagraphLooks: ReadonlyMap<string, readonly PropertyLook[]>;
  /** The default paragraph font size, in half-points. */
  fontHalfPoints: number;
  /** Every style by id, for the run looks cell text resolves through. */
  stylesById: ReadonlyMap<string, XmlElement>;
  /** What the document defaults state about run fonts. */
  defaultRunLook: RunLook;
  /** The default paragraph style, which unstyled cell paragraphs take. */
  defaultParagraphStyle: string | undefined;
  theme: ThemeFonts;
  /** Each table style's own `w:tblLook` flags, inherited ones included. */
  tableStyleLooks: ReadonlyMap<string, TableLookFlags>;
};

/** The `w:tblLook` flags, in the order `CT_TblLook` declares them, with their `w:val` bits. */
const TABLE_LOOK_BITS = {
  firstRow: 0x00_20,
  lastRow: 0x00_40,
  firstColumn: 0x00_80,
  lastColumn: 0x01_00,
  noHBand: 0x02_00,
  noVBand: 0x04_00,
} as const;

type TableLookFlags = Record<keyof typeof TABLE_LOOK_BITS, boolean>;

const TABLE_LOOK_FLAGS = Object.keys(
  TABLE_LOOK_BITS,
) as (keyof TableLookFlags)[];

/**
 * A new table's look: header row formatting, banded rows, no first or last
 * column or last row formatting.
 */
const DEFAULT_TABLE_LOOK: TableLookFlags = {
  firstRow: true,
  lastRow: false,
  firstColumn: false,
  lastColumn: false,
  noHBand: false,
  noVBand: true,
};

const isOn = (value: string): boolean =>
  value !== "0" && value !== "false" && value !== "off";

/**
 * The flags a `w:tblLook` states: each explicit attribute, else its bit of
 * `w:val`, else off.
 */
const tableLookFlags = (look: XmlElement): TableLookFlags => {
  const val = wAttribute(look, "val");
  const parsed = val === undefined ? 0 : Number.parseInt(val, 16);
  const bits = Number.isNaN(parsed) ? 0 : parsed;
  const flags = { ...DEFAULT_TABLE_LOOK };
  for (const flag of TABLE_LOOK_FLAGS) {
    const stated = wAttribute(look, flag);
    flags[flag] =
      stated === undefined
        ? // oxlint-disable-next-line no-bitwise -- w:val is an OOXML bitmask
          (bits & TABLE_LOOK_BITS[flag]) !== 0
        : isOn(stated);
  }
  return flags;
};

const tableLookIn = (table: XmlElement): TableLookFlags | undefined => {
  const properties = childElements(table).find((child) => isW(child, "tblPr"));
  const look = childElements(properties ?? {}).find((child) =>
    isW(child, "tblLook"),
  );
  return look === undefined ? undefined : tableLookFlags(look);
};

/** A table style's `w:tblLook`, from it or the style it is based on. */
const tableStyleLook = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string,
): TableLookFlags | undefined => {
  const seen = new Set<string>();
  let current: string | undefined = id;
  while (current !== undefined && !seen.has(current)) {
    seen.add(current);
    const style = byId.get(current);
    if (style === undefined) return undefined;
    const look = tableLookIn(style);
    if (look !== undefined) return look;
    const basedOn = childElements(style).find((child) => isW(child, "basedOn"));
    current = basedOn === undefined ? undefined : wAttribute(basedOn, "val");
  }
  return undefined;
};

/** The table style a table names, if any. */
const tableStyleOf = (table: XmlElement): string | undefined => {
  const properties = childElements(table).find((child) => isW(child, "tblPr"));
  const style = childElements(properties ?? {}).find((child) =>
    isW(child, "tblStyle"),
  );
  return style === undefined ? undefined : wAttribute(style, "val");
};

/** The paragraph properties a table style gives its cells' text. */
const TABLE_PARAGRAPH_LOOK = ["spacing", "ind", "jc"] as const;

/** One WordprocessingML property element, by local names, to rebuild in another part. */
type PropertyLook = {
  name: (typeof TABLE_PARAGRAPH_LOOK)[number] | "keepNext" | "keepLines";
  attributes: Record<string, string>;
};

const lookOf = (
  name: PropertyLook["name"],
  element: XmlElement,
): PropertyLook => ({
  name,
  attributes: Object.fromEntries(
    Object.entries(element.attributes ?? {}).flatMap(([attribute, value]) =>
      WORDPROCESSINGML.has(attributeNamespace(element, attribute) ?? "")
        ? [[localNameOf(attribute), String(value)]]
        : [],
    ),
  ),
});

const tableParagraphLook = (
  byId: ReadonlyMap<string, XmlElement>,
  id: string,
): PropertyLook[] => {
  const found = new Map<PropertyLook["name"], PropertyLook>();
  const seen = new Set<string>();
  let current: string | undefined = id;
  while (current !== undefined && !seen.has(current)) {
    seen.add(current);
    const style = byId.get(current);
    if (style === undefined) break;
    const properties = childElements(style).find((child) => isW(child, "pPr"));
    for (const child of childElements(properties ?? {})) {
      const name = TABLE_PARAGRAPH_LOOK.find((look) => isW(child, look));
      if (name !== undefined && !found.has(name))
        found.set(name, lookOf(name, child));
    }
    const basedOn = childElements(style).find((child) => isW(child, "basedOn"));
    current = basedOn === undefined ? undefined : wAttribute(basedOn, "val");
  }
  return TABLE_PARAGRAPH_LOOK.flatMap((name) => {
    const look = found.get(name);
    return look === undefined ? [] : [look];
  });
};

const fontSizeIn = (container: XmlElement | undefined): number | undefined => {
  const runProperties = childElements(container ?? {}).find((child) =>
    isW(child, "rPr"),
  );
  const size = childElements(runProperties ?? {}).find((child) =>
    isW(child, "sz"),
  );
  const value = Number(wAttribute(size ?? {}, "val"));
  return Number.isFinite(value) && value > 0 ? value : undefined;
};

const styleNameKey = (type: string, name: string): string =>
  `${type}:${name.toLowerCase()}`;

const templateFacts = (
  styles: XmlElement | null,
  numbering: XmlElement | null,
  themePart: XmlElement | null,
): TemplateFacts => {
  const paragraphStyles = new Set<string>();
  const characterStyles = new Set<string>();
  const tableStyles = new Set<string>();
  const byId = new Map<string, XmlElement>();
  const byName = new Map<string, string>();
  let defaultParagraph: XmlElement | undefined;
  let docDefaults: XmlElement | undefined;
  for (const style of childElements(styles ?? {})) {
    if (isW(style, "docDefaults")) {
      docDefaults = childElements(style).find((child) =>
        isW(child, "rPrDefault"),
      );
    }
    if (!isW(style, "style")) continue;
    const id = wAttribute(style, "styleId");
    if (id === undefined) continue;
    byId.set(id, style);
    const type = wAttribute(style, "type");
    const name = childElements(style).find((child) => isW(child, "name"));
    const named = name === undefined ? undefined : wAttribute(name, "val");
    if (named !== undefined)
      byName.set(styleNameKey(type ?? "paragraph", named), id);
    if (type === "character") characterStyles.add(id);
    if (type === "paragraph") {
      paragraphStyles.add(id);
      const isDefault = wAttribute(style, "default");
      if (isDefault === "1" || isDefault === "true") defaultParagraph = style;
    }
    if (type === "table") tableStyles.add(id);
  }
  const theme = themeFontsOf(themePart);
  const numIds = new Set<number>();
  for (const instance of childElements(numbering ?? {})) {
    if (isW(instance, "num")) numIds.add(Number(wAttribute(instance, "numId")));
  }
  return {
    paragraphStyles,
    characterStyles,
    tableStyles,
    styleIdsByName: byName,
    numIds,
    tableParagraphLooks: new Map(
      [...tableStyles].map((id) => [id, tableParagraphLook(byId, id)]),
    ),
    fontHalfPoints:
      fontSizeIn(defaultParagraph) ??
      fontSizeIn(docDefaults) ??
      DEFAULT_FONT_HALF_POINTS,
    stylesById: byId,
    defaultRunLook: runLookIn(
      childElements(docDefaults ?? {}).find((child) => isW(child, "rPr")),
      theme,
    ),
    defaultParagraphStyle:
      defaultParagraph === undefined
        ? undefined
        : wAttribute(defaultParagraph, "styleId"),
    theme,
    tableStyleLooks: new Map(
      [...tableStyles].flatMap((id) => {
        const look = tableStyleLook(byId, id);
        return look === undefined ? [] : [[id, look] as const];
      }),
    ),
  };
};

/** Where a top-level body block sits relative to the boundaries. */
const matchesBoundary = (element: XmlElement, boundary: string): boolean => {
  const upper = boundary.toUpperCase();
  let matched = false;
  walkElements(element, (inner) => {
    if (matched || !isW(inner, "p")) return;
    const id = Object.entries(inner.attributes ?? {}).find(
      ([attribute]) =>
        localNameOf(attribute) === "paraId" &&
        attributeNamespace(inner, attribute) === W14,
    )?.[1];
    if (String(id ?? "").toUpperCase() === upper) matched = true;
    else if (paragraphText(inner).includes(boundary)) matched = true;
  });
  return matched;
};

const paraIdOf = (element: XmlElement): string | undefined => {
  const id = Object.entries(element.attributes ?? {}).find(
    ([attribute]) =>
      localNameOf(attribute) === "paraId" &&
      attributeNamespace(element, attribute) === W14,
  )?.[1];
  return id === undefined ? undefined : String(id).toUpperCase();
};

/** The look of the first kept body table of each table style ("" for none). */
const keptTableLooks = (
  children: readonly XmlElement[],
  removedIndexes: ReadonlySet<number>,
): Map<string, TableLookFlags> => {
  const looks = new Map<string, TableLookFlags>();
  for (const [index, child] of children.entries()) {
    if (removedIndexes.has(index)) continue;
    walkElements(child, (inner) => {
      if (!isW(inner, "tbl")) return;
      const key = tableStyleOf(inner) ?? "";
      const look = tableLookIn(inner);
      if (look !== undefined && !looks.has(key)) looks.set(key, look);
    });
  }
  return looks;
};

// --- writing ---------------------------------------------------------------------

/** Where a bookmark a cross-reference names sits. */
type BookmarkTarget =
  | {
      kind: "block";
      /** The `_Ref` bookmark written around the block's text. */
      name: string;
      paragraph: XmlElement;
      /** The block's own text, which a `text` reference shows. */
      text: string;
    }
  | {
      kind: "note";
      name: string;
      /** The `w:footnoteReference` the note's number belongs to. */
      reference: XmlElement;
    };

/** A REF or NOTEREF field whose instruction and result wait for every target. */
type PendingReference = {
  run: ReferenceRun;
  instruction: XmlElement;
  result: XmlElement;
};

/** Cross-reference bookkeeping shared by the body and the notes. */
type References = {
  targets: Map<string, BookmarkTarget>;
  pending: PendingReference[];
  nextBookmarkId: () => string;
  nextBookmarkName: () => string;
};

/** The footnotes part the content's notes go into, and how they are styled. */
type NoteSink = {
  root: XmlElement;
  w14Prefix: string | undefined;
  textStyle: string;
  referenceStyle: string;
  nextId: () => string;
};

/** The numbering part, for list restarts. */
type NumberingState = {
  root: XmlElement | null;
  /** Restarted list levels (`numId:level`) and the instance they continue in. */
  restarted: Map<string, number>;
  touched: boolean;
};

type BlockBuilder = {
  body: XmlElement;
  w14Prefix: string | undefined;
  nextParaId: () => string;
  facts: TemplateFacts;
  styles: ReadonlyMap<Construct, ConstructStyle>;
  textWidth: number;
  /** The height text may take on a page of the content's section. */
  textHeight: number;
  /** Tables written so far, to name a table in a warning. */
  tables: number;
  /** The look of the first kept template table of each table style ("" for none). */
  keptTableLooks: ReadonlyMap<string, TableLookFlags>;
  references: References;
  /** `null` when the content has no footnotes. */
  notes: NoteSink | null;
  numbering: NumberingState;
  /** Each image block's file and the relationship that embeds it. */
  images: ReadonlyMap<ContentBlock, PlacedImage>;
  /** Fresh `wp:docPr` ids. */
  nextDrawingId: () => number;
  /** Whether the main document is Strict OOXML. */
  strict: boolean;
  /** The text indent of the content's last paragraph when it is numbered. */
  listIndent?: number | undefined;
};

type PlacedImage = { media: ImageMedia; relationshipId: string };

/** A construct's format with the vertical position dropped when the run states one. */
const underRun = (format: RunFormat, run: RunFormat): RunFormat => {
  if (run.superscript === undefined && run.subscript === undefined)
    return format;
  const { superscript: _superscript, subscript: _subscript, ...rest } = format;
  return rest;
};

/**
 * The run property elements a format states, in schema order: an explicit
 * `false` writes the property off, so it cancels what a style turns on.
 */
const formatElements = (
  parent: XmlElement,
  format: RunFormat,
): XmlElement[] => {
  const written = new Set<string>();
  return RUN_FORMATS.flatMap(([key, element]) => {
    const value = format[key];
    if (value === undefined || written.has(element)) return [];
    if (element === "vertAlign") {
      // Superscript and subscript share one element; an off is the baseline.
      if (
        value === false &&
        format[key === "superscript" ? "subscript" : "superscript"] === true
      )
        return [];
      written.add(element);
      return [
        createWElement(parent, element, { val: value ? key : "baseline" }),
      ];
    }
    written.add(element);
    if (element === "u")
      return [
        createWElement(parent, element, { val: value ? "single" : "none" }),
      ];
    return [
      value
        ? createWElement(parent, element)
        : createWElement(parent, element, { val: "0" }),
    ];
  });
};

const runPropertiesElement = (
  parent: XmlElement,
  format: RunFormat,
  style?: string,
): XmlElement[] => {
  const properties = createWElement(parent, "rPr");
  properties.elements = [
    ...(style === undefined
      ? []
      : [createWElement(properties, "rStyle", { val: style })]),
    ...formatElements(properties, format),
  ];
  return properties.elements.length === 0 ? [] : [properties];
};

const textElement = (parent: XmlElement, text: string): XmlElement => {
  const element = createWElement(parent, "t");
  element.attributes = { "xml:space": "preserve" };
  element.elements = [{ type: "text", text }];
  return element;
};

const runElement = (builder: BlockBuilder, run: TextRun): XmlElement => {
  const element = createWElement(builder.body, "r");
  const children: XmlElement[] = runPropertiesElement(element, run);
  const pieces = run.text.split(/(\t|\n)/u);
  for (const piece of pieces) {
    if (piece === "") continue;
    if (piece === "\t") {
      children.push(createWElement(element, "tab"));
      continue;
    }
    if (piece === "\n") {
      children.push(createWElement(element, "br"));
      continue;
    }
    children.push(textElement(element, piece));
  }
  element.elements = children;
  return element;
};

/** A complex field's runs: begin, instruction, separator, result, end. */
const referenceElements = (
  builder: BlockBuilder,
  run: ReferenceRun,
): XmlElement[] => {
  const fieldRun = (child: XmlElement): XmlElement => {
    const element = createWElement(builder.body, "r");
    element.elements = [...runPropertiesElement(element, run), child];
    return element;
  };
  const fieldChar = (type: string) =>
    fieldRun(createWElement(builder.body, "fldChar", { fldCharType: type }));
  const instruction = createWElement(builder.body, "instrText");
  instruction.attributes = { "xml:space": "preserve" };
  const result = textElement(builder.body, "");
  builder.references.pending.push({ run, instruction, result });
  return [
    fieldChar("begin"),
    fieldRun(instruction),
    fieldChar("separate"),
    fieldRun(result),
    fieldChar("end"),
  ];
};

const bookmarkElements = (
  builder: BlockBuilder,
  name: string,
): { start: XmlElement; end: XmlElement } => {
  const id = builder.references.nextBookmarkId();
  return {
    start: createWElement(builder.body, "bookmarkStart", { id, name }),
    end: createWElement(builder.body, "bookmarkEnd", { id }),
  };
};

const registerTarget = (
  builder: BlockBuilder,
  name: string,
  target: BookmarkTarget,
  warnings: Set<string>,
): void => {
  if (builder.references.targets.has(name)) {
    warnings.add(
      `Bookmark ${JSON.stringify(name)} is named twice; references go to the first.`,
    );
    return;
  }
  builder.references.targets.set(name, target);
};

/** A footnote in the notes part, and the reference mark that calls it. */
const footnoteElements = (
  builder: BlockBuilder,
  run: FootnoteRun,
  warnings: Set<string>,
): XmlElement[] => {
  const sink = builder.notes;
  if (sink === null)
    return panic("A footnote was written without a notes part");
  const id = sink.nextId();
  const noteBuilder: BlockBuilder = {
    ...builder,
    body: sink.root,
    w14Prefix: sink.w14Prefix,
  };
  const mark = createWElement(sink.root, "r");
  mark.elements = [
    ...runPropertiesElement(mark, {}, sink.referenceStyle),
    createWElement(mark, "footnoteRef"),
  ];
  const paragraph = paragraphElement(noteBuilder, {
    style: sink.textStyle,
    runs: [{ kind: "text", text: " " }, ...run.runs],
    warnings,
  });
  const properties = childElements(paragraph).filter((child) =>
    isW(child, "pPr"),
  );
  paragraph.elements = [
    ...properties,
    mark,
    ...childElements(paragraph).filter((child) => !isW(child, "pPr")),
  ];
  const note = createWElement(sink.root, "footnote", { id });
  note.elements = [paragraph];
  sink.root.elements = [...(sink.root.elements ?? []), note];

  const reference = createWElement(builder.body, "r");
  const call = createWElement(reference, "footnoteReference", { id });
  reference.elements = [
    ...runPropertiesElement(reference, {}, sink.referenceStyle),
    call,
  ];
  if (run.bookmark === undefined) return [reference];
  const name = builder.references.nextBookmarkName();
  const { start, end } = bookmarkElements(builder, name);
  registerTarget(
    builder,
    run.bookmark,
    { kind: "note", name, reference: call },
    warnings,
  );
  return [start, reference, end];
};

const inlineElements = (
  builder: BlockBuilder,
  run: InlineRun,
  warnings: Set<string>,
): XmlElement[] => {
  switch (run.kind) {
    case "text":
      return [runElement(builder, run)];
    case "ref":
      return referenceElements(builder, run);
    case "footnote":
      return footnoteElements(builder, run, warnings);
    default: {
      const unreachable: never = run;
      return panic("Unhandled inline run", { unreachable });
    }
  }
};

type ParagraphOptions = {
  style?: string | undefined;
  numbering?: { numId: number; level: number } | undefined;
  /** Direct paragraph properties, such as a table cell's alignment. */
  look?: readonly PropertyLook[] | undefined;
  runs: readonly InlineRun[];
  /** The name cross-references use for this paragraph. */
  bookmark?: string | undefined;
  /** Direct run formatting for every run and the paragraph mark; a run's own wins. */
  format?: RunFormat | undefined;
  warnings: Set<string>;
};

const paragraphElement = (
  builder: BlockBuilder,
  {
    style,
    numbering,
    look = [],
    runs: ownRuns,
    bookmark,
    format,
    warnings,
  }: ParagraphOptions,
): XmlElement => {
  const runs =
    format === undefined
      ? ownRuns
      : ownRuns.map((run) =>
          run.kind === "footnote" ? run : { ...underRun(format, run), ...run },
        );
  const mark = format === undefined ? [] : formatElements(builder.body, format);
  const paragraph = createWElement(builder.body, "p");
  if (builder.w14Prefix !== undefined) {
    paragraph.attributes = {
      [`${builder.w14Prefix}:paraId`]: builder.nextParaId(),
    };
  }
  const children: XmlElement[] = [];
  if (
    style !== undefined ||
    numbering !== undefined ||
    look.length > 0 ||
    mark.length > 0
  ) {
    const properties = createWElement(paragraph, "pPr");
    properties.elements = [];
    if (style !== undefined) {
      insertChildInOrder(
        properties,
        createWElement(properties, "pStyle", { val: style }),
        PARAGRAPH_PROPERTIES,
      );
    }
    if (numbering !== undefined) {
      const numPr = createWElement(properties, "numPr");
      numPr.elements = [
        createWElement(numPr, "ilvl", { val: String(numbering.level) }),
        createWElement(numPr, "numId", { val: String(numbering.numId) }),
      ];
      insertChildInOrder(properties, numPr, PARAGRAPH_PROPERTIES);
    }
    for (const { name, attributes } of look) {
      insertChildInOrder(
        properties,
        createWElement(properties, name, attributes),
        PARAGRAPH_PROPERTIES,
      );
    }
    if (mark.length > 0) {
      const markProperties = createWElement(properties, "rPr");
      markProperties.elements = mark;
      insertChildInOrder(properties, markProperties, PARAGRAPH_PROPERTIES);
    }
    children.push(properties);
  }
  const content = runs.flatMap((run) => inlineElements(builder, run, warnings));
  if (bookmark === undefined) {
    children.push(...content);
  } else {
    const name = builder.references.nextBookmarkName();
    const { start, end } = bookmarkElements(builder, name);
    children.push(start, ...content, end);
    registerTarget(
      builder,
      bookmark,
      {
        kind: "block",
        name,
        paragraph,
        text: runs.map((run) => (run.kind === "text" ? run.text : "")).join(""),
      },
      warnings,
    );
  }
  paragraph.elements = children;
  return paragraph;
};

/**
 * The table's `w:tblLook`. Without one, each reader picks its own look:
 * some apply none of the table style's conditional formatting, others turn
 * on first row and first column formatting even for a table with no header
 * row. The flags follow a kept template table of the same style, else the
 * style's own look, else {@link DEFAULT_TABLE_LOOK}; first row formatting
 * is on exactly when the table has a header row.
 */
const tableLookFlagsFor = (
  builder: BlockBuilder,
  style: string | undefined,
  header: boolean,
): TableLookFlags => ({
  ...(builder.keptTableLooks.get(style ?? "") ??
    (style === undefined
      ? undefined
      : builder.facts.tableStyleLooks.get(style)) ??
    DEFAULT_TABLE_LOOK),
  firstRow: header,
});

const tableLookElement = (
  builder: BlockBuilder,
  properties: XmlElement,
  flags: TableLookFlags,
): XmlElement => {
  const bits = TABLE_LOOK_FLAGS.reduce(
    (sum, flag) => sum + (flags[flag] ? TABLE_LOOK_BITS[flag] : 0),
    0,
  );
  // Strict WordprocessingML has no `w:val` bitmask; transitional states both,
  // the bitmask for readers of the first edition and the flags for later ones.
  const strict = builder.body.namespaceUri === STRICT_WORDPROCESSINGML;
  return createWElement(properties, "tblLook", {
    ...(strict
      ? {}
      : { val: bits.toString(16).toUpperCase().padStart(4, "0") }),
    ...Object.fromEntries(
      TABLE_LOOK_FLAGS.map((flag) => [flag, flags[flag] ? "1" : "0"]),
    ),
  });
};

/** The table regions whose conditional formats a cell falls in, in the order they apply. */
const cellRegions = (
  flags: TableLookFlags,
  row: number,
  rows: number,
  column: number,
  columns: number,
): TableRegion[] => [
  ...(flags.firstRow && row === 0 ? (["firstRow"] as const) : []),
  ...(flags.lastRow && row === rows - 1 && rows > 1
    ? (["lastRow"] as const)
    : []),
  ...(flags.firstColumn && column === 0 ? (["firstCol"] as const) : []),
  ...(flags.lastColumn && column === columns - 1 && columns > 1
    ? (["lastCol"] as const)
    : []),
];

/**
 * The font a cell's text sets in: the document defaults, then the table
 * style and the conditional formats the cell falls in, then the cell
 * paragraph's style (the mapped table text style, else the default one).
 */
const cellFontFor = (
  builder: BlockBuilder,
  style: string | undefined,
  regions: readonly TableRegion[],
): CellFont => {
  const { facts } = builder;
  const paragraphStyle =
    builder.styles.get("tableText")?.style ?? facts.defaultParagraphStyle;
  let look = overRunLook(
    facts.defaultRunLook,
    styleRunLook(facts.stylesById, style, facts.theme),
  );
  for (const region of regions)
    look = overRunLook(
      look,
      tableRegionRunLook(facts.stylesById, style, region, facts.theme),
    );
  look = overRunLook(
    look,
    styleRunLook(facts.stylesById, paragraphStyle, facts.theme),
  );
  return cellFontOf(look, facts.fontHalfPoints);
};

/** One row's height estimate, in twentieths of a point. */
const rowHeight = (
  cells: readonly { lines: readonly MeasuredLine[]; font: CellFont }[],
  widths: readonly number[],
  margin: number,
  spacing: PropertyLook | undefined,
): number => {
  const before = Number(spacing?.attributes["before"] ?? 0) || 0;
  const after = Number(spacing?.attributes["after"] ?? 0) || 0;
  const line = Number(spacing?.attributes["line"] ?? 240) || 240;
  const rule = spacing?.attributes["lineRule"] ?? "auto";
  return maxOf(
    cells.map(({ lines, font }, column) => {
      const single = font.halfPoints * 10 * SINGLE_LINE;
      const height =
        rule === "auto"
          ? (single * line) / 240
          : Math.max(line, rule === "exact" ? 0 : single);
      const count = lineCount(lines, (widths[column] ?? 0) - 2 * margin);
      return before + after + count * height;
    }),
    0,
  );
};

const tableElement = (
  builder: BlockBuilder,
  block: Extract<ContentBlock, { type: "table" }>,
  warnings: Set<string>,
  ordinal: number,
  /** The indent from the margin, in twentieths of a point. */
  indent: number,
): XmlElement => {
  const tableWidth = Math.max(builder.textWidth - indent, 1);
  const table = createWElement(builder.body, "tbl");
  const columns = maxOf(
    block.rows.map((row) => row.length),
    1,
  );
  const style = builder.styles.get("table")?.style;
  const flags = tableLookFlagsFor(builder, style, block.header);
  // Every cell's words, measured in the font its text sets in.
  const measured = block.rows.map((cells, row) =>
    Array.from({ length: columns }, (_, column) => {
      const font = cellFontFor(
        builder,
        style,
        cellRegions(flags, row, block.rows.length, column, columns),
      );
      return {
        font,
        ...measureCell(
          (cells[column] ?? []).filter((run) => run.kind === "text"),
          font,
        ),
      };
    }),
  );
  const broken = new Set<string>();
  const needs: ColumnNeed[] = Array.from({ length: columns }, (_, column) => {
    let word = 0;
    let line = 0;
    for (const row of measured) {
      const cell = row[column];
      if (cell === undefined) continue;
      const cap = longestUnbrokenWord(cell.font);
      for (const [index, width] of cell.lines
        .flatMap(({ words }) => words)
        .entries()) {
        if (width > cap) broken.add(cell.texts[index] ?? "");
        word = Math.max(word, Math.min(width, cap));
      }
      for (const measuredLine of cell.lines)
        line = Math.max(line, lineWidth(measuredLine));
    }
    return { word, line };
  });
  const styleMargin =
    style === undefined
      ? undefined
      : tableStyleCellMargin(builder.facts.stylesById, style);
  const margin = styleMargin ?? DEFAULT_CELL_MARGIN;
  const fit = fitTableColumns(needs, tableWidth, margin, block.widths);
  const { widths } = fit;
  const label = `Table ${String(ordinal)}`;
  if (!fit.fits) {
    warnings.add(
      `${label} has ${String(columns)} columns whose longest words need more than the text width even with ${String(MIN_CELL_MARGIN)} twip cell margins; some words will break inside their cells.`,
    );
  }
  if (broken.size > 0) {
    warnings.add(
      `${label}: ${[...broken]
        .slice(0, 3)
        .map((word) => JSON.stringify(word))
        .join(
          ", ",
        )}${broken.size > 3 ? ` and ${String(broken.size - 3)} more` : ""} ${broken.size === 1 ? "is" : "are"} too long for a column and will break inside ${broken.size === 1 ? "its cell" : "their cells"}.`,
    );
  }
  // Cell text takes the mapped table text style, or else the table style's
  // own alignment, indents and spacing, never the body text's.
  const textStyle = builder.styles.get("tableText");
  // The header row's text takes the tableHeader mapping over tableText.
  const headerStyle = block.header
    ? builder.styles.get("tableHeader")
    : undefined;
  const styleLook =
    style === undefined
      ? []
      : (builder.facts.tableParagraphLooks.get(style) ?? []);
  const strict = builder.body.namespaceUri === STRICT_WORDPROCESSINGML;
  const look: PropertyLook[] =
    textStyle === undefined
      ? [
          ...styleLook.filter(({ name }) => name === "spacing"),
          styleLook.find(({ name }) => name === "ind") ?? {
            name: "ind",
            attributes: strict
              ? { start: "0", end: "0", firstLine: "0" }
              : { left: "0", right: "0", firstLine: "0" },
          },
          styleLook.find(({ name }) => name === "jc") ?? {
            name: "jc",
            attributes: { val: strict ? "start" : "left" },
          },
        ]
      : [];
  const properties = createWElement(table, "tblPr");
  properties.elements = [];
  const tableProperties = SEQUENCE_CHILDREN["table-properties"];
  const add = (element: XmlElement) =>
    insertChildInOrder(properties, element, tableProperties);
  if (style !== undefined)
    add(createWElement(properties, "tblStyle", { val: style }));
  if (indent > 0) {
    // An indented table spans what is left of the text width.
    add(
      createWElement(properties, "tblW", {
        w: String(tableWidth),
        type: "dxa",
      }),
    );
    add(
      createWElement(properties, "tblInd", {
        w: String(indent),
        type: "dxa",
      }),
    );
  } else {
    add(createWElement(properties, "tblW", { w: "5000", type: "pct" }));
  }
  if (style === undefined) {
    const borders = createWElement(properties, "tblBorders");
    borders.elements = [
      "top",
      "left",
      "bottom",
      "right",
      "insideH",
      "insideV",
    ].map((edge) =>
      createWElement(borders, edge, {
        val: "single",
        sz: "4",
        space: "0",
        color: "auto",
      }),
    );
    add(borders);
  }
  // A fixed layout keeps the measured widths: an automatic one lets a reader
  // re-fit the columns to their content and break the words again.
  add(createWElement(properties, "tblLayout", { type: "fixed" }));
  if (fit.margin !== margin) {
    const margins = createWElement(properties, "tblCellMar");
    margins.elements = (strict ? ["start", "end"] : ["left", "right"]).map(
      (side) =>
        createWElement(margins, side, { w: String(fit.margin), type: "dxa" }),
    );
    add(margins);
  }
  add(tableLookElement(builder, properties, flags));
  const grid = createWElement(table, "tblGrid");
  grid.elements = widths.map((width) =>
    createWElement(grid, "gridCol", { w: String(width) }),
  );
  const spacing =
    textStyle === undefined
      ? styleLook.find(({ name }) => name === "spacing")
      : undefined;
  const unsplit = builder.textHeight * UNSPLIT_ROW_SHARE;
  const rows = block.rows.map((cells, index) => {
    const row = createWElement(table, "tr");
    row.elements = [];
    const rowProperties = createWElement(row, "trPr");
    rowProperties.elements = [];
    // A short row moves to the next page whole rather than leave part of
    // itself behind; a tall one may still break.
    if (
      rowHeight(measured[index] ?? [], widths, fit.margin, spacing) <= unsplit
    )
      rowProperties.elements.push(createWElement(rowProperties, "cantSplit"));
    if (index === 0 && block.header)
      rowProperties.elements.push(createWElement(rowProperties, "tblHeader"));
    if (rowProperties.elements.length > 0) row.elements.push(rowProperties);
    for (let column = 0; column < columns; column += 1) {
      const cell = createWElement(row, "tc");
      const cellProperties = createWElement(cell, "tcPr");
      cellProperties.elements = [
        createWElement(cellProperties, "tcW", {
          w: String(widths[column] ?? 0),
          type: "dxa",
        }),
      ];
      const cellStyle =
        index === 0 && headerStyle !== undefined
          ? {
              ...textStyle,
              ...headerStyle,
              run: { ...textStyle?.run, ...headerStyle.run },
            }
          : textStyle;
      cell.elements = [
        cellProperties,
        paragraphElement(builder, {
          style: cellStyle?.style,
          numbering:
            cellStyle?.numId === undefined
              ? undefined
              : { numId: cellStyle.numId, level: cellStyle.level ?? 0 },
          look: cellStyle?.style === undefined ? look : [],
          runs: cells[column] ?? [],
          format: cellStyle?.run,
          warnings,
        }),
      ];
      row.elements.push(cell);
    }
    return row;
  });
  table.elements = [properties, grid, ...rows];
  return table;
};

const resolvedStyle = (
  builder: BlockBuilder,
  construct: Construct,
  fallback: string | undefined,
): ConstructStyle => {
  const mapped = builder.styles.get(construct);
  if (mapped !== undefined) return mapped;
  return fallback !== undefined && builder.facts.paragraphStyles.has(fallback)
    ? { style: fallback }
    : {};
};

/** The numbering a paragraph style states, through the styles it is based on. */
const styleNumbering = (
  facts: TemplateFacts,
  numbering: XmlElement | null,
  styleId: string | undefined,
): { numId: number; level: number } | undefined => {
  const seen = new Set<string>();
  let current = styleId;
  let level: number | undefined;
  while (current !== undefined && !seen.has(current)) {
    seen.add(current);
    const style = facts.stylesById.get(current);
    if (style === undefined) return undefined;
    const properties = childElements(style).find((child) => isW(child, "pPr"));
    const numPr = childElements(properties ?? {}).find((child) =>
      isW(child, "numPr"),
    );
    const levelElement = childElements(numPr ?? {}).find((child) =>
      isW(child, "ilvl"),
    );
    if (levelElement !== undefined && level === undefined)
      level = Number(wAttribute(levelElement, "val"));
    const numIdElement = childElements(numPr ?? {}).find((child) =>
      isW(child, "numId"),
    );
    if (numIdElement !== undefined) {
      const numId = Number(wAttribute(numIdElement, "val"));
      if (!Number.isInteger(numId) || !isNumberingReference(numId))
        return undefined;
      return {
        numId,
        level: level ?? linkedLevel(numbering, numId, styleId ?? current) ?? 0,
      };
    }
    const basedOn = childElements(style).find((child) => isW(child, "basedOn"));
    current = basedOn === undefined ? undefined : wAttribute(basedOn, "val");
  }
  return undefined;
};

/** The abstract definition a numbering instance uses. */
const abstractNumIdOf = (
  numbering: XmlElement | null,
  numId: number,
): string | undefined => {
  const instance = childElements(numbering ?? {}).find(
    (child) =>
      isW(child, "num") && wAttribute(child, "numId") === String(numId),
  );
  const abstract = childElements(instance ?? {}).find((child) =>
    isW(child, "abstractNumId"),
  );
  return abstract === undefined ? undefined : wAttribute(abstract, "val");
};

const abstractDefinition = (
  numbering: XmlElement | null,
  numId: number,
): XmlElement | undefined => {
  const abstractId = abstractNumIdOf(numbering, numId);
  return childElements(numbering ?? {}).find(
    (child) =>
      isW(child, "abstractNum") &&
      wAttribute(child, "abstractNumId") === abstractId,
  );
};

/** The level of an abstract definition linked to a paragraph style (`w:lvl/w:pStyle`). */
const linkedLevel = (
  numbering: XmlElement | null,
  numId: number,
  styleId: string,
): number | undefined => {
  for (const level of childElements(
    abstractDefinition(numbering, numId) ?? {},
  )) {
    if (!isW(level, "lvl")) continue;
    const linked = childElements(level).find((child) => isW(child, "pStyle"));
    if (linked !== undefined && wAttribute(linked, "val") === styleId)
      return Number(wAttribute(level, "ilvl"));
  }
  return undefined;
};

/** The number a level of an instance's abstract definition starts at. */
const levelStart = (
  numbering: XmlElement | null,
  numId: number,
  level: number,
): number => {
  const definition = childElements(
    abstractDefinition(numbering, numId) ?? {},
  ).find(
    (child) => isW(child, "lvl") && wAttribute(child, "ilvl") === String(level),
  );
  const start = childElements(definition ?? {}).find((child) =>
    isW(child, "start"),
  );
  const value = Number(wAttribute(start ?? {}, "val") ?? 1);
  return Number.isInteger(value) ? value : 1;
};

/** A new instance of `numId`'s abstract definition, with `level` starting over. */
const restartedInstance = (
  state: NumberingState,
  numId: number,
  level: number,
): number | undefined => {
  const { root } = state;
  if (root === null) return undefined;
  const abstractId = abstractNumIdOf(root, numId);
  if (abstractId === undefined) return undefined;
  const used = childElements(root).flatMap((child) =>
    isW(child, "num") ? [Number(wAttribute(child, "numId"))] : [],
  );
  const created = maxOf(used, 0) + 1;
  const instance = createWElement(root, "num", { numId: String(created) });
  const override = createWElement(instance, "lvlOverride", {
    ilvl: String(level),
  });
  override.elements = [
    createWElement(override, "startOverride", {
      val: String(levelStart(root, numId, level)),
    }),
  ];
  instance.elements = [
    createWElement(instance, "abstractNumId", { val: abstractId }),
    override,
  ];
  // Instances follow the abstract definitions and precede w:numIdMacAtCleanup.
  const children = root.elements ?? [];
  const last = children.findLastIndex(
    (child) => child.type === "element" && isW(child, "num"),
  );
  children.splice(last === -1 ? children.length : last + 1, 0, instance);
  root.elements = children;
  state.touched = true;
  return created;
};

/**
 * The numbering a block's paragraph states: its mapped instance, else the
 * one its style carries only when a restart moved that list level to a new
 * instance, which every later paragraph of the level then joins.
 */
const blockNumbering = (
  builder: BlockBuilder,
  block: Exclude<ContentBlock, { type: "table" | "image" }>,
  style: string | undefined,
  mapped: { numId: number; level: number } | undefined,
  warnings: Set<string>,
): { numId: number; level: number } | undefined => {
  const effective =
    mapped ?? styleNumbering(builder.facts, builder.numbering.root, style);
  // `numId` 0 states no numbering, overriding the style's.
  if (effective === undefined || !isNumberingReference(effective.numId)) {
    if (block.restart === true)
      warnings.add(
        `A block asks to restart its list but has no numbering; map its style or numbering in styles.`,
      );
    return effective;
  }
  const key = `${String(effective.numId)}:${String(effective.level)}`;
  if (block.restart === true) {
    const created = restartedInstance(
      builder.numbering,
      effective.numId,
      effective.level,
    );
    if (created === undefined) {
      warnings.add(
        `Numbering instance ${String(effective.numId)} cannot restart: the template defines no abstract numbering for it.`,
      );
    } else {
      builder.numbering.restarted.set(key, created);
    }
  }
  const restarted = builder.numbering.restarted.get(key);
  if (restarted !== undefined)
    return { numId: restarted, level: effective.level };
  return mapped;
};

/**
 * An image block's paragraph, holding the picture inline, and its caption.
 * The paragraph takes the block's style, else the style map's `image`,
 * else the template's normal style; single line spacing (so a fixed line
 * height does not clip the picture) and no first line indent. The caption
 * takes the map's `caption`, else the built-in Caption style.
 */
const imageElements = (
  builder: BlockBuilder,
  block: Extract<ContentBlock, { type: "image" }>,
  warnings: Set<string>,
): XmlElement[] => {
  const placed =
    builder.images.get(block) ?? panic("An image block was not read");
  const styled = builder.styles.get("image") ?? {};
  const size = fitImage({
    media: placed.media,
    widthCm: block.widthCm,
    textWidth: builder.textWidth,
    textHeight: builder.textHeight,
  });
  if (size.shrunk) {
    warnings.add(
      `An image is ${(size.cx / EMU_PER_CM).toFixed(1)} cm wide, not the ${String(block.widthCm)} cm asked, to fit the page.`,
    );
  }
  const paragraph = paragraphElement(builder, {
    style: block.style ?? styled.style,
    numbering:
      styled.numId === undefined
        ? undefined
        : { numId: styled.numId, level: styled.level ?? 0 },
    look: [
      ...(block.caption === undefined
        ? []
        : [{ name: "keepNext" as const, attributes: {} }]),
      { name: "spacing", attributes: { line: "240", lineRule: "auto" } },
      { name: "ind", attributes: { firstLine: "0" } },
    ],
    runs: [],
    format: styled.run,
    warnings,
  });
  const run = createWElement(paragraph, "r");
  const drawing = createWElement(run, "drawing");
  drawing.elements = [
    inlineDrawing({
      id: builder.nextDrawingId(),
      relationshipId: placed.relationshipId,
      cx: size.cx,
      cy: size.cy,
      alt: block.alt,
      strict: builder.strict,
    }),
  ];
  run.elements = [drawing];
  paragraph.elements = [...(paragraph.elements ?? []), run];
  if (block.caption === undefined) return [paragraph];
  const captionStyled = builder.styles.get("caption");
  const builtIn = builder.facts.styleIdsByName.get(
    styleNameKey("paragraph", "caption"),
  );
  const caption = paragraphElement(builder, {
    style:
      captionStyled?.style ??
      (captionStyled === undefined ? builtIn : undefined),
    numbering:
      captionStyled?.numId === undefined
        ? undefined
        : { numId: captionStyled.numId, level: captionStyled.level ?? 0 },
    runs: block.caption,
    format: captionStyled?.run,
    warnings,
  });
  return [paragraph, caption];
};

/** The left indent an `w:ind` states, in twentieths of a point. */
const leftIndentIn = (ind: XmlElement | undefined): number | undefined => {
  if (ind === undefined) return undefined;
  const value = Number(wAttribute(ind, "left") ?? wAttribute(ind, "start"));
  return Number.isFinite(value) ? value : undefined;
};

/**
 * Where a numbered paragraph's text starts: its own indent, else its list
 * level's, else its style's. `undefined` when it is not numbered.
 */
const listTextIndent = (
  builder: BlockBuilder,
  paragraph: XmlElement,
): number | undefined => {
  const properties = childElements(paragraph).find((child) =>
    isW(child, "pPr"),
  );
  const own = (name: string) =>
    childElements(properties ?? {}).find((child) => isW(child, name));
  const styleId = wAttribute(own("pStyle") ?? {}, "val");
  const numPr = own("numPr");
  const numIdElement = childElements(numPr ?? {}).find((child) =>
    isW(child, "numId"),
  );
  const levelElement = childElements(numPr ?? {}).find((child) =>
    isW(child, "ilvl"),
  );
  const numbering =
    numIdElement === undefined
      ? styleNumbering(builder.facts, builder.numbering.root, styleId)
      : {
          numId: Number(wAttribute(numIdElement, "val")),
          level: Number(wAttribute(levelElement ?? {}, "val") ?? 0),
        };
  if (numbering === undefined || !isNumberingReference(numbering.numId))
    return undefined;
  const level = childElements(
    abstractDefinition(builder.numbering.root, numbering.numId) ?? {},
  ).find(
    (child) =>
      isW(child, "lvl") &&
      wAttribute(child, "ilvl") === String(numbering.level),
  );
  const levelProperties = childElements(level ?? {}).find((child) =>
    isW(child, "pPr"),
  );
  const styleIndent =
    styleId === undefined
      ? undefined
      : tableParagraphLook(builder.facts.stylesById, styleId).find(
          ({ name }) => name === "ind",
        );
  return (
    leftIndentIn(own("ind")) ??
    leftIndentIn(
      childElements(levelProperties ?? {}).find((child) => isW(child, "ind")),
    ) ??
    Number(
      styleIndent?.attributes["left"] ?? styleIndent?.attributes["start"] ?? 0,
    )
  );
};

/** The space a table leaves below it: its own, else the normal style's space after, else 6 pt. */
const spaceAfterTable = (
  builder: BlockBuilder,
  block: Extract<ContentBlock, { type: "table" }>,
): number => {
  if (block.spaceAfterPt !== undefined)
    return Math.round(block.spaceAfterPt * 20);
  const normal = builder.facts.defaultParagraphStyle;
  const spacing =
    normal === undefined
      ? undefined
      : tableParagraphLook(builder.facts.stylesById, normal).find(
          ({ name }) => name === "spacing",
        );
  const after = Number(spacing?.attributes["after"]);
  return Number.isFinite(after) && after > 0
    ? after
    : DEFAULT_SPACE_AFTER_TABLE;
};

const statesSpaceBefore = (block: ContentBlock): boolean =>
  block.type !== "table" &&
  block.type !== "image" &&
  block.layout?.spaceBeforePt !== undefined;

/**
 * Give the paragraph after a table room above it: a table has no space
 * after of its own, so without this the paragraph sits right under it.
 */
const spaceAboveParagraph = (
  builder: BlockBuilder,
  paragraph: XmlElement,
  space: number,
): void => {
  if (space <= 0) return;
  let properties = childElements(paragraph).find((child) => isW(child, "pPr"));
  if (properties === undefined) {
    properties = createWElement(paragraph, "pPr");
    properties.elements = [];
    paragraph.elements = [properties, ...(paragraph.elements ?? [])];
  }
  const styleId = wAttribute(
    childElements(properties).find((child) => isW(child, "pStyle")) ?? {},
    "val",
  );
  const styleSpacing = tableParagraphLook(
    builder.facts.stylesById,
    styleId ?? builder.facts.defaultParagraphStyle ?? "",
  ).find(({ name }) => name === "spacing");
  const spacing = ensureWChild(properties, "spacing", PARAGRAPH_PROPERTIES);
  const before = Number(
    wAttribute(spacing, "before") ?? styleSpacing?.attributes["before"] ?? 0,
  );
  if (Number.isFinite(before) && before >= space) return;
  setWAttribute(spacing, "before", String(space));
};

const ON_OFF = { on: {}, off: { val: "0" } } as const;

/** The direct paragraph properties a block's layout states. */
const layoutLook = (
  strict: boolean,
  layout: ParagraphLayout | undefined,
): PropertyLook[] => {
  if (layout === undefined) return [];
  const look: PropertyLook[] = [];
  const { spaceBeforePt, spaceAfterPt, align, keepNext, keepLines } = layout;
  if (keepNext !== undefined)
    look.push({
      name: "keepNext",
      attributes: ON_OFF[keepNext ? "on" : "off"],
    });
  if (keepLines !== undefined)
    look.push({
      name: "keepLines",
      attributes: ON_OFF[keepLines ? "on" : "off"],
    });
  if (spaceBeforePt !== undefined || spaceAfterPt !== undefined)
    look.push({
      name: "spacing",
      attributes: {
        ...(spaceBeforePt !== undefined && {
          before: String(Math.round(spaceBeforePt * 20)),
        }),
        ...(spaceAfterPt !== undefined && {
          after: String(Math.round(spaceAfterPt * 20)),
        }),
      },
    });
  if (align !== undefined)
    look.push({ name: "jc", attributes: { val: jcValue(strict, align) } });
  return look;
};

/** `w:jc` for an alignment, in the template's namespace profile. */
const jcValue = (strict: boolean, align: ParagraphAlignment): string => {
  switch (align) {
    case "justify":
      return "both";
    case "center":
      return "center";
    case "left":
      return strict ? "start" : "left";
    case "right":
      return strict ? "end" : "right";
    default: {
      const unreachable: never = align;
      return panic("Unhandled paragraph alignment", { unreachable });
    }
  }
};

const blockElements = (
  builder: BlockBuilder,
  block: ContentBlock,
  warnings: Set<string>,
): XmlElement[] => {
  switch (block.type) {
    case "table": {
      builder.tables += 1;
      const indent =
        block.indentCm === undefined
          ? (builder.listIndent ?? 0)
          : Math.round(block.indentCm * TWIPS_PER_CM);
      return [tableElement(builder, block, warnings, builder.tables, indent)];
    }
    case "image":
      return imageElements(builder, block, warnings);
    case "heading": {
      const styled = resolvedStyle(
        builder,
        HEADING_CONSTRUCTS[block.level - 1] ?? "h1",
        `Heading${String(block.level)}`,
      );
      return [
        paragraphElement(builder, {
          style: styled.style,
          numbering: blockNumbering(
            builder,
            block,
            styled.style,
            styled.numId === undefined
              ? undefined
              : { numId: styled.numId, level: styled.level ?? 0 },
            warnings,
          ),
          look: layoutLook(builder.strict, block.layout),
          runs: block.runs,
          bookmark: block.bookmark,
          format: styled.run,
          warnings,
        }),
      ];
    }
    case "list": {
      const construct = block.ordered ? "numberedParagraph" : "list";
      const styled =
        builder.styles.get(construct) ?? builder.styles.get("list") ?? {};
      if (styled.numId === undefined && styled.style === undefined) {
        warnings.add(
          `${block.ordered ? "Numbered" : "Bullet"} items have no style or numbering; map ${construct} in styles.`,
        );
      }
      return [
        paragraphElement(builder, {
          style: styled.style,
          numbering: blockNumbering(
            builder,
            block,
            styled.style,
            styled.numId === undefined
              ? undefined
              : {
                  numId: styled.numId,
                  level: (styled.level ?? 0) + block.level,
                },
            warnings,
          ),
          look: layoutLook(builder.strict, block.layout),
          runs: block.runs,
          bookmark: block.bookmark,
          format: styled.run,
          warnings,
        }),
      ];
    }
    case "paragraph":
    case "numberedParagraph":
    case "quote": {
      const styled = resolvedStyle(
        builder,
        block.type,
        block.type === "quote" ? "Quote" : undefined,
      );
      const style = block.style ?? styled.style;
      const mapped =
        block.numbering ??
        (styled.numId === undefined
          ? undefined
          : { numId: styled.numId, level: styled.level ?? 0 });
      return [
        paragraphElement(builder, {
          style,
          numbering: blockNumbering(builder, block, style, mapped, warnings),
          look: layoutLook(builder.strict, block.layout),
          runs: block.runs,
          bookmark: block.bookmark,
          format: styled.run,
          warnings,
        }),
      ];
    }
    default: {
      const unreachable: never = block;
      return panic("Unhandled content block", { unreachable });
    }
  }
};

/** Every style id and numbering instance the content uses, checked against the template. */
const checkReferences = (
  blocks: readonly ContentBlock[],
  styles: ReadonlyMap<Construct, ConstructStyle>,
  facts: TemplateFacts,
): Result<void, FolioCliError> => {
  for (const [construct, { style, numId }] of styles) {
    const kind = STYLE_KINDS[construct];
    const known = {
      table: facts.tableStyles,
      character: facts.characterStyles,
      paragraph: facts.paragraphStyles,
    }[kind];
    if (style !== undefined && !known.has(style)) {
      return Result.err(
        invalidInput(
          `styles.${construct} names ${JSON.stringify(style)}, which the template defines no ${kind} style for.`,
        ),
      );
    }
    if (isNumberingReference(numId) && !facts.numIds.has(numId)) {
      return Result.err(
        invalidInput(
          `styles.${construct} names numbering instance ${String(numId)}, which the template does not define.`,
        ),
      );
    }
  }
  for (const block of blocks) {
    if (
      block.type !== "table" &&
      block.type !== "heading" &&
      block.type !== "list" &&
      block.style !== undefined &&
      !facts.paragraphStyles.has(block.style)
    ) {
      return Result.err(
        invalidInput(
          `A block names style ${JSON.stringify(block.style)}, which the template does not define.`,
        ),
      );
    }
    const numId =
      block.type === "paragraph" ||
      block.type === "numberedParagraph" ||
      block.type === "quote"
        ? block.numbering?.numId
        : undefined;
    if (isNumberingReference(numId) && !facts.numIds.has(numId)) {
      return Result.err(
        invalidInput(
          `A block names numbering instance ${String(numId)}, which the template does not define.`,
        ),
      );
    }
  }
  return Result.ok(undefined);
};

/**
 * The section properties of the section the content lands in: the first
 * kept section break at or after the insertion point, else the final one.
 */
const contentSection = (
  children: readonly XmlElement[],
  anchor: number,
  removed: ReadonlySet<number>,
): XmlElement | undefined => {
  for (const [index, child] of children.entries()) {
    if (index < anchor || removed.has(index)) continue;
    if (isW(child, "sectPr")) return child;
    if (!isW(child, "p")) continue;
    const properties = childElements(child).find((inner) => isW(inner, "pPr"));
    const section = childElements(properties ?? {}).find((inner) =>
      isW(inner, "sectPr"),
    );
    if (section !== undefined) return section;
  }
  return children.findLast((child) => isW(child, "sectPr"));
};

/** The width text may take in a section's columns, in twentieths of a point. */
const textWidthOf = (section: XmlElement | undefined): number => {
  const size = childElements(section ?? {}).find((child) => isW(child, "pgSz"));
  const margins = childElements(section ?? {}).find((child) =>
    isW(child, "pgMar"),
  );
  const page = Number(wAttribute(size ?? {}, "w"));
  const left = Number(
    wAttribute(margins ?? {}, "left") ??
      wAttribute(margins ?? {}, "start") ??
      0,
  );
  const right = Number(
    wAttribute(margins ?? {}, "right") ?? wAttribute(margins ?? {}, "end") ?? 0,
  );
  const width = page - left - right;
  if (!Number.isFinite(width) || width <= 0) return DEFAULT_TEXT_WIDTH;
  // Evenly set newspaper columns divide the width.
  const columns = childElements(section ?? {}).find((child) =>
    isW(child, "cols"),
  );
  const count = Number(wAttribute(columns ?? {}, "num") ?? 1);
  const equal = wAttribute(columns ?? {}, "equalWidth");
  if (
    !Number.isInteger(count) ||
    count < 2 ||
    equal === "0" ||
    equal === "false"
  )
    return width;
  const space = Number(wAttribute(columns ?? {}, "space") ?? 720);
  const column = Math.floor(
    (width - (Number.isFinite(space) ? space : 720) * (count - 1)) / count,
  );
  return column > 0 ? column : width;
};

/** The height text may take on a section's pages, in twentieths of a point. */
const textHeightOf = (section: XmlElement | undefined): number => {
  const size = childElements(section ?? {}).find((child) => isW(child, "pgSz"));
  const margins = childElements(section ?? {}).find((child) =>
    isW(child, "pgMar"),
  );
  const page = Number(wAttribute(size ?? {}, "h"));
  const top = Math.abs(Number(wAttribute(margins ?? {}, "top") ?? 0));
  const bottom = Math.abs(Number(wAttribute(margins ?? {}, "bottom") ?? 0));
  const height = page - top - bottom;
  return Number.isFinite(height) && height > 0 ? height : DEFAULT_TEXT_HEIGHT;
};

/** Fresh `w14:paraId` values, none of them already used in the package. */
const paragraphIds = (
  pkg: OoxmlPackage,
  parts: readonly string[],
): (() => string) => {
  const used = new Set<string>();
  for (const part of parts) {
    const root = pkg.root(part);
    if (root.isErr() || root.value === null) continue;
    walkElements(root.value, (element) => {
      const id = isW(element, "p") ? paraIdOf(element) : undefined;
      if (id !== undefined) used.add(id);
    });
  }
  let next = FIRST_PARAGRAPH_ID;
  return () => {
    while (used.has(next.toString(16).toUpperCase().padStart(8, "0")))
      next += 1;
    if (next > MAX_PARAGRAPH_ID) next = 1;
    const id = next.toString(16).toUpperCase().padStart(8, "0");
    used.add(id);
    next += 1;
    return id;
  };
};

/** Section breaks (`w:sectPr`) inside one body block. */
const sectionBreaksIn = (element: XmlElement | undefined): number => {
  let count = 0;
  if (element !== undefined) {
    walkElements(element, (inner) => {
      if (isW(inner, "sectPr")) count += 1;
    });
  }
  return count;
};

const FIELD_PLACEHOLDER = /\{\{\s*([^{}]+?)\s*\}\}/gu;

/**
 * Fill `{{name}}` fields and exact-text replacements in every paragraph of a
 * part. With `unhighlight`, each run that held replaced text loses its
 * highlighting, counted in `unhighlighted.runs`.
 */
const fillText = (
  root: XmlElement,
  fields: ReadonlyMap<string, string>,
  replacements: ReadonlyMap<string, string>,
  counts: Record<string, number>,
  unhighlighted?: { runs: number },
): boolean => {
  let changed = false;
  walkElements(root, (paragraph) => {
    if (!isW(paragraph, "p")) return;
    const text = paragraphText(paragraph);
    const edits: { start: number; end: number; text: string; key: string }[] =
      [];
    for (const match of text.matchAll(FIELD_PLACEHOLDER)) {
      const key = match[1] ?? "";
      const value = fields.get(key);
      if (value === undefined) continue;
      edits.push({
        start: match.index,
        end: match.index + match[0].length,
        text: value,
        key,
      });
    }
    for (const [find, value] of replacements) {
      let from = text.indexOf(find);
      while (from !== -1) {
        edits.push({
          start: from,
          end: from + find.length,
          text: value,
          key: find,
        });
        from = text.indexOf(find, from + find.length);
      }
    }
    if (edits.length === 0) return;
    const unhighlight =
      unhighlighted === undefined
        ? undefined
        : (run: XmlElement): void => {
            if (dropRunHighlight(run)) unhighlighted.runs += 1;
          };
    if (replaceParagraphText(paragraph, edits, unhighlight) > 0) changed = true;
    for (const { key } of edits) counts[key] = (counts[key] ?? 0) + 1;
  });
  return changed;
};

// --- notes, cross-references, form cells, templates ---------------------------------

const WORDPROCESSINGML_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";
const FOOTNOTES_CONTENT_TYPE = `${WORDPROCESSINGML_CONTENT_TYPE}.footnotes+xml`;
const RELATIONSHIPS_NAMESPACE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Main-part content types of a template, and the document type each becomes. */
const TEMPLATE_MAIN_TYPES: ReadonlyMap<string, string> = new Map([
  [
    `${WORDPROCESSINGML_CONTENT_TYPE}.template.main+xml`,
    `${WORDPROCESSINGML_CONTENT_TYPE}.document.main+xml`,
  ],
  [
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
    "application/vnd.ms-word.document.macroEnabled.main+xml",
  ],
]);

/** Settings children that follow `w:footnotePr` in `CT_Settings`. */
const SETTINGS_AFTER_FOOTNOTES = [
  "footnotePr",
  "endnotePr",
  "compat",
  "docVars",
  "rsids",
  "mathPr",
  "attachedSchema",
  "themeFontLang",
  "clrSchemeMapping",
  "doNotIncludeSubdocsInStats",
  "doNotAutoCompressPictures",
  "forceUpgrade",
  "captions",
  "readModeInkLockDown",
  "smartTagType",
  "schemaLibrary",
  "shapeDefaults",
  "doNotEmbedSmartTags",
  "decimalSymbol",
  "listSeparator",
];

/** The runs a block shows: its text, its cells', or its caption's. */
const blockRuns = (block: ContentBlock): readonly InlineRun[] => {
  if (block.type === "table") return block.rows.flat(2);
  if (block.type === "image") return block.caption ?? [];
  return block.runs;
};

const contentHasNotes = (blocks: readonly ContentBlock[]): boolean =>
  blocks.some((block) =>
    blockRuns(block).some((run) => run.kind === "footnote"),
  );

const w14PrefixOf = (root: XmlElement): string | undefined =>
  Object.entries(root.attributes ?? {})
    .find(
      ([attribute, value]) => attribute.startsWith("xmlns:") && value === W14,
    )?.[0]
    .slice("xmlns:".length);

type PartRoot = { part: string; root: XmlElement };

/** The part the main document relates with `type`, parsed. */
const relatedRoot = (
  pkg: OoxmlPackage,
  main: string,
  type: string,
): Result<PartRoot | null, FolioCliError> => {
  const relationships = pkg.relationships(main);
  if (relationships.isErr()) return Result.err(relationships.error);
  const part = relationships.value.find(
    (relationship) => relationship.type === type,
  )?.part;
  if (part === undefined || part === null || pkg.find(part) === undefined)
    return Result.ok(null);
  return pkg
    .root(part)
    .map((root) =>
      root === null ? null : { part: pkg.find(part) ?? part, root },
    );
};

/** The footnotes part, created with its separators when the template has none. */
const footnotesPart = (
  pkg: OoxmlPackage,
  main: string,
  body: XmlElement,
): Result<PartRoot, FolioCliError> => {
  const existing = relatedRoot(pkg, main, RELATIONSHIP_TYPES.footnotes);
  if (existing.isErr()) return Result.err(existing.error);
  if (existing.value !== null) return Result.ok(existing.value);
  const w = body.namespaceUri ?? [...WORDPROCESSINGML][0] ?? "";
  const separator = (type: string, id: string, mark: string) =>
    `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:${mark}/></w:r></w:p></w:footnote>`;
  const part = path.posix.join(path.posix.dirname(main), "footnotes.xml");
  if (pkg.find(part) !== undefined)
    return Result.err(
      cliError({
        code: FOLIO_CLI_ERROR_CODES.invalidDocument,
        message: `The template has a ${part} its main document does not relate.`,
      }),
    );
  const created = pkg.create(
    part,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:footnotes xmlns:w="${w}" xmlns:w14="${W14}" xmlns:r="${RELATIONSHIPS_NAMESPACE}">${separator("separator", "-1", "separator")}${separator("continuationSeparator", "0", "continuationSeparator")}</w:footnotes>`,
    FOOTNOTES_CONTENT_TYPE,
  );
  if (created.isErr()) return Result.err(created.error);
  const related = pkg.relate(main, RELATIONSHIP_TYPES.footnotes, part);
  if (related.isErr()) return Result.err(related.error);
  const settings = relatedRoot(pkg, main, RELATIONSHIP_TYPES.settings);
  if (settings.isErr()) return Result.err(settings.error);
  if (
    settings.value !== null &&
    !childElements(settings.value.root).some((child) =>
      isW(child, "footnotePr"),
    )
  ) {
    const { root } = settings.value;
    const properties = createWElement(root, "footnotePr");
    properties.elements = ["-1", "0"].map((id) =>
      createWElement(properties, "footnote", { id }),
    );
    insertChildInOrder(root, properties, SETTINGS_AFTER_FOOTNOTES);
    pkg.touch(settings.value.part);
  }
  const root = pkg.root(part);
  if (root.isErr()) return Result.err(root.error);
  return root.value === null
    ? Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.invalidDocument,
          message: `The footnotes part ${part} could not be created.`,
        }),
      )
    : Result.ok({ part, root: root.value });
};

/** Replace `parent`'s `name` child with `element`, in schema order. */
const replaceChild = (
  parent: XmlElement,
  element: XmlElement,
  order: readonly string[],
): void => {
  const name = localNameOf(element.name ?? "");
  parent.elements = (parent.elements ?? []).filter(
    (child) => !isW(child, name),
  );
  insertChildInOrder(parent, element, order);
};

/** Whether `ancestor` is `id` or a style `id` is based on, through `basedOn`. */
const inheritsFrom = (
  styles: ReadonlyMap<string, XmlElement>,
  id: string,
  ancestor: string,
): boolean => {
  const seen = new Set<string>();
  for (
    let current: string | undefined = id;
    current !== undefined && !seen.has(current);
    current = wAttribute(
      childElements(styles.get(current) ?? {}).find((child) =>
        isW(child, "basedOn"),
      ) ?? {},
      "val",
    )
  ) {
    if (current === ancestor) return true;
    seen.add(current);
  }
  return false;
};

/**
 * Add each defined paragraph style to the template's styles part, or change
 * the one it names: the properties a definition states replace the style's
 * own, and the rest stay.
 */
const defineStyles = (
  pkg: OoxmlPackage,
  main: string,
  definitions: ReadonlyMap<string, StyleDefinition>,
  strict: boolean,
): Result<void, FolioCliError> => {
  const part = relatedRoot(pkg, main, RELATIONSHIP_TYPES.styles);
  if (part.isErr()) return Result.err(part.error);
  if (part.value === null)
    return Result.err(
      invalidInput("The template has no styles part to define styles in."),
    );
  const { root } = part.value;
  const byId = new Map<string, XmlElement>();
  let defaultStyle: string | undefined;
  for (const style of childElements(root)) {
    const id = isW(style, "style") ? wAttribute(style, "styleId") : undefined;
    if (id === undefined) continue;
    byId.set(id, style);
    const isDefault = wAttribute(style, "default");
    if (
      wAttribute(style, "type") === "paragraph" &&
      (isDefault === "1" || isDefault === "true")
    )
      defaultStyle = id;
  }
  const paragraphStyle = (id: string): boolean =>
    wAttribute(byId.get(id) ?? {}, "type") === "paragraph";
  for (const [id, definition] of definitions) {
    const where = `defineStyles.${id}`;
    let style = byId.get(id);
    if (style !== undefined && !paragraphStyle(id))
      return Result.err(
        invalidInput(
          `${where} names a ${wAttribute(style, "type") ?? "non-paragraph"} style; only paragraph styles can be defined.`,
        ),
      );
    const basedOn =
      definition.basedOn ?? (style === undefined ? defaultStyle : undefined);
    if (basedOn !== undefined && !paragraphStyle(basedOn))
      return Result.err(
        invalidInput(
          `${where}.basedOn names ${JSON.stringify(basedOn)}, which is no paragraph style of the template.`,
        ),
      );
    if (basedOn !== undefined && inheritsFrom(byId, basedOn, id))
      return Result.err(
        invalidInput(`${where}.basedOn would make the style its own base.`),
      );
    const { next } = definition;
    if (next !== undefined && next !== id && !paragraphStyle(next))
      return Result.err(
        invalidInput(
          `${where}.next names ${JSON.stringify(next)}, which is no paragraph style of the template.`,
        ),
      );
    if (style === undefined) {
      style = createWElement(root, "style", {
        type: "paragraph",
        customStyle: "1",
        styleId: id,
      });
      style.elements = [
        createWElement(style, "name", { val: definition.name ?? id }),
        createWElement(style, "qFormat"),
      ];
      root.elements = [...(root.elements ?? []), style];
      byId.set(id, style);
    } else if (definition.name !== undefined) {
      replaceChild(
        style,
        createWElement(style, "name", { val: definition.name }),
        STYLE_CHILDREN,
      );
    }
    if (basedOn !== undefined)
      replaceChild(
        style,
        createWElement(style, "basedOn", { val: basedOn }),
        STYLE_CHILDREN,
      );
    if (next !== undefined)
      replaceChild(
        style,
        createWElement(style, "next", { val: next }),
        STYLE_CHILDREN,
      );
    const look = layoutLook(strict, definition.layout);
    if (look.length > 0) {
      const properties = ensureWChild(style, "pPr", STYLE_CHILDREN);
      for (const { name, attributes } of look) {
        if (name !== "spacing") {
          replaceChild(
            properties,
            createWElement(properties, name, attributes),
            PARAGRAPH_PROPERTIES,
          );
          continue;
        }
        // Spacing keeps the line spacing and sides the definition leaves out.
        const spacing = ensureWChild(
          properties,
          "spacing",
          PARAGRAPH_PROPERTIES,
        );
        for (const [side, value] of Object.entries(attributes))
          setWAttribute(spacing, side, value);
      }
    }
    const { run, sizePt } = definition;
    const runElements = run === undefined ? [] : formatElements(style, run);
    if (sizePt !== undefined) {
      const halfPoints = String(Math.round(sizePt * 2));
      runElements.push(
        createWElement(style, "sz", { val: halfPoints }),
        createWElement(style, "szCs", { val: halfPoints }),
      );
    }
    if (runElements.length > 0) {
      const properties = ensureWChild(style, "rPr", STYLE_CHILDREN);
      for (const element of runElements)
        replaceChild(properties, adopt(properties, element), RUN_PROPERTIES);
    }
  }
  pkg.touch(part.value.part);
  return Result.ok(undefined);
};

type NoteStyleOptions = {
  pkg: OoxmlPackage;
  main: string;
  facts: TemplateFacts;
  mapped: string | undefined;
  type: "paragraph" | "character";
  /** The built-in style's name, which stays English whatever the id. */
  name: string;
  /** The id a created style takes. */
  id: string;
  /** The created style's own properties. */
  properties: string;
};

/**
 * The style a footnote part takes: the one `styles` maps, else the
 * template's built-in style by name (its id is localized), else a minimal
 * one created in the styles part.
 */
const noteStyle = ({
  pkg,
  main,
  facts,
  mapped,
  type,
  name,
  id,
  properties,
}: NoteStyleOptions): Result<string, FolioCliError> => {
  if (mapped !== undefined) return Result.ok(mapped);
  const known = facts.styleIdsByName.get(styleNameKey(type, name));
  if (known !== undefined) return Result.ok(known);
  const styles = relatedRoot(pkg, main, RELATIONSHIP_TYPES.styles);
  if (styles.isErr()) return Result.err(styles.error);
  if (styles.value === null)
    return Result.err(
      invalidInput(
        `The template has no styles part to add the ${name} style to.`,
      ),
    );
  let free = id;
  for (let suffix = 2; facts.stylesById.has(free); suffix += 1)
    free = `${id}${String(suffix)}`;
  const { root, part } = styles.value;
  const parsed = parseXml(
    `<w:styles xmlns:w="${root.namespaceUri ?? ""}"><w:style w:type="${type}" w:styleId="${free}"><w:name w:val="${name}"/><w:uiPriority w:val="99"/>${properties}</w:style></w:styles>`,
  );
  const style = childElements(childElements(parsed).at(0) ?? {}).at(0);
  if (style === undefined) return panic("A built-in style failed to parse");
  root.elements = [...(root.elements ?? []), adopt(root, style)];
  pkg.touch(part);
  return Result.ok(free);
};

/** `element` rebuilt under `parent`, spelled with its prefix and namespace scope. */
const adopt = (parent: XmlElement, element: XmlElement): XmlElement => {
  const copy = createWElement(
    parent,
    localNameOf(element.name ?? ""),
    Object.fromEntries(
      Object.entries(element.attributes ?? {}).map(([name, value]) => [
        localNameOf(name),
        String(value),
      ]),
    ),
  );
  copy.elements = childElements(element).map((child) => adopt(copy, child));
  return copy;
};

/** Where the content's footnotes go, and how they are styled. */
const noteSink = (
  pkg: OoxmlPackage,
  main: string,
  body: XmlElement,
  facts: TemplateFacts,
  styles: ReadonlyMap<Construct, ConstructStyle>,
): Result<NoteSink, FolioCliError> => {
  const notes = footnotesPart(pkg, main, body);
  if (notes.isErr()) return Result.err(notes.error);
  const textStyle = noteStyle({
    pkg,
    main,
    facts,
    mapped: styles.get("footnoteText")?.style,
    type: "paragraph",
    name: "footnote text",
    id: "FootnoteText",
    properties: `${facts.defaultParagraphStyle === undefined ? "" : `<w:basedOn w:val="${facts.defaultParagraphStyle}"/>`}<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr>`,
  });
  if (textStyle.isErr()) return Result.err(textStyle.error);
  const referenceStyle = noteStyle({
    pkg,
    main,
    facts,
    mapped: styles.get("footnoteReference")?.style,
    type: "character",
    name: "footnote reference",
    id: "FootnoteReference",
    properties: '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>',
  });
  if (referenceStyle.isErr()) return Result.err(referenceStyle.error);
  const { root, part } = notes.value;
  pkg.touch(part);
  let next = maxOf(
    childElements(root).flatMap((note) =>
      isW(note, "footnote") ? [Number(wAttribute(note, "id") ?? 0)] : [],
    ),
    0,
  );
  return Result.ok({
    root,
    w14Prefix: w14PrefixOf(root),
    textStyle: textStyle.value,
    referenceStyle: referenceStyle.value,
    nextId: () => {
      next += 1;
      return String(next);
    },
  });
};

/** Bookmark ids and `_Ref` names that clash with none in the package. */
const referenceBookkeeping = (
  pkg: OoxmlPackage,
  parts: readonly string[],
): References => {
  const names = new Set<string>();
  const ids: number[] = [];
  const visit = (element: XmlElement): void => {
    if (!isW(element, "bookmarkStart") && !isW(element, "bookmarkEnd")) return;
    const value = Number(wAttribute(element, "id"));
    if (Number.isInteger(value)) ids.push(value);
    const name = wAttribute(element, "name");
    if (name !== undefined) names.add(name.toLowerCase());
  };
  for (const part of parts) {
    const root = pkg.root(part);
    if (root.isOk() && root.value !== null) walkElements(root.value, visit);
  }
  let id = maxOf(ids, 0);
  let serial = FIRST_REFERENCE_BOOKMARK;
  return {
    targets: new Map(),
    pending: [],
    nextBookmarkId: () => {
      id += 1;
      return String(id);
    },
    nextBookmarkName: () => {
      while (names.has(`_ref${String(serial)}`)) serial += 1;
      const name = `_Ref${String(serial)}`;
      names.add(name.toLowerCase());
      serial += 1;
      return name;
    },
  };
};

/** Hidden cross-reference bookmarks are conventionally `_Ref` and a number. */
const FIRST_REFERENCE_BOOKMARK = 100_000_001;

/** A label without the periods that close it, as REF's number switches show it. */
const withoutTrailingPeriods = (label: string): string =>
  label.trimEnd().replace(/\.+$/u, "");

type ParagraphNumbers = { number: string; fullNumber: string };

/**
 * The number each numbered body paragraph shows, by paragraph id: alone
 * (REF `\n`) and in full context (REF `\w`). A level whose text does not
 * already show every level above it is prefixed with the full number of the
 * deepest level above it the same abstract list has reached.
 */
const paragraphNumbers = (
  reviewer: FolioDocxReviewer,
  numbering: XmlElement | null,
): Map<string, ParagraphNumbers> => {
  const levelTexts = new Map(
    reviewer
      .readNumberingDefinitions()
      .map(({ numId, level, levelText }) => [
        `${String(numId)}:${String(level)}`,
        levelText,
      ]),
  );
  const contexts = new Map<string, string[]>();
  const numbers = new Map<string, ParagraphNumbers>();
  for (const block of reviewer.snapshot().blocks) {
    if (block.kind === "diagnostic") continue;
    const reference = block.listReference;
    const label = block.displayLabel;
    if (reference === undefined || label === undefined) continue;
    const { numId, level } = reference;
    const list =
      abstractNumIdOf(numbering, numId) ?? `instance:${String(numId)}`;
    const context = contexts.get(list) ?? [];
    context.length = level;
    const own = withoutTrailingPeriods(label);
    const levelText = levelTexts.get(`${String(numId)}:${String(level)}`) ?? "";
    const shown = [...levelText.matchAll(/%(\d)/gu)].map(
      (match) => Number(match[1]) - 1,
    );
    const highest = minOf(shown, level);
    // The deepest level above that the list has reached gives the context.
    const prefix =
      context
        .slice(0, Math.max(highest, 0))
        .findLast((full) => full !== undefined) ?? "";
    const fullNumber = `${prefix}${own}`;
    context[level] = fullNumber;
    contexts.set(list, context);
    numbers.set(block.id.toUpperCase(), { number: own, fullNumber });
  }
  return numbers;
};

/** The number each footnote reference mark shows, in body order. */
const footnoteNumbers = (
  body: XmlElement,
  settings: XmlElement | null,
): Map<XmlElement, string> => {
  const properties = childElements(settings ?? {}).find((child) =>
    isW(child, "footnotePr"),
  );
  const start = childElements(properties ?? {}).find((child) =>
    isW(child, "numStart"),
  );
  let next = Number(wAttribute(start ?? {}, "val") ?? 1);
  if (!Number.isInteger(next)) next = 1;
  const numbers = new Map<XmlElement, string>();
  walkElements(body, (element) => {
    if (!isW(element, "footnoteReference")) return;
    const custom = wAttribute(element, "customMarkFollows");
    if (custom !== undefined && isOn(custom)) return;
    numbers.set(element, String(next));
    next += 1;
  });
  return numbers;
};

const setText = (element: XmlElement, text: string): void => {
  element.elements = [{ type: "text", text }];
};

/**
 * Write each cross-reference's field instruction and the result a field
 * update would show: a paragraph's number (alone or in full context) or text, or a
 * footnote's number. Numbers come from folio's reading of the written
 * document, so they follow the template's numbering definitions.
 */
const resolveReferences = async (
  pkg: OoxmlPackage,
  main: string,
  body: XmlElement,
  references: References,
  warnings: Set<string>,
): Promise<Result<void, FolioCliError>> => {
  const { pending, targets } = references;
  if (pending.length === 0) return Result.ok(undefined);
  for (const { run } of pending) {
    if (!targets.has(run.target))
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.notFound,
          message: `A cross-reference names bookmark ${JSON.stringify(run.target)}, which no block or footnote carries.`,
        }),
      );
    const target = targets.get(run.target);
    if (
      target?.kind === "note" &&
      run.format !== undefined &&
      run.format !== "number"
    )
      return Result.err(
        invalidInput(
          `A cross-reference to footnote ${JSON.stringify(run.target)} shows its number; format ${JSON.stringify(run.format)} applies to blocks.`,
        ),
      );
  }
  const needsNumbers = pending.some(
    ({ run }) =>
      targets.get(run.target)?.kind === "block" && run.format !== "text",
  );
  const numbering = relatedRoot(pkg, main, RELATIONSHIP_TYPES.numbering);
  if (numbering.isErr()) return Result.err(numbering.error);
  let numbers = new Map<string, ParagraphNumbers>();
  if (needsNumbers) {
    const bytes = await pkg.toBytes();
    const reviewer = await Result.tryPromise({
      try: () => FolioDocxReviewer.fromBuffer(bytes.slice().buffer),
      catch: (error) =>
        cliError({
          code: FOLIO_CLI_ERROR_CODES.invalidDocument,
          message: `The filled document could not be read to number its cross-references: ${error instanceof Error ? error.message : String(error)}`,
        }),
    });
    if (reviewer.isErr()) return Result.err(reviewer.error);
    numbers = paragraphNumbers(reviewer.value, numbering.value?.root ?? null);
  }
  const settings = relatedRoot(pkg, main, RELATIONSHIP_TYPES.settings);
  if (settings.isErr()) return Result.err(settings.error);
  const notes = footnoteNumbers(body, settings.value?.root ?? null);
  for (const { run, instruction, result } of pending) {
    const target = targets.get(run.target);
    if (target === undefined) continue;
    if (target.kind === "note") {
      setText(instruction, ` NOTEREF ${target.name} \\h `);
      setText(result, notes.get(target.reference) ?? "");
      continue;
    }
    const format = run.format ?? "fullNumber";
    const switches = { fullNumber: " \\w", number: " \\n", text: "" }[format];
    setText(instruction, ` REF ${target.name}${switches} \\h `);
    if (format === "text") {
      setText(result, target.text);
      continue;
    }
    const id = paraIdOf(target.paragraph);
    const shown = id === undefined ? undefined : numbers.get(id);
    if (shown === undefined) {
      warnings.add(
        `Bookmark ${JSON.stringify(run.target)} is on a paragraph without a number; its ${format} reference shows nothing.`,
      );
      setText(result, "");
      continue;
    }
    setText(result, shown[format]);
  }
  return Result.ok(undefined);
};

/** Each label's value for a form table: the cell to the label's right takes it. */
type CellValues = ReadonlyMap<string, InlineRun[]>;

const cellValuesFrom = (value: unknown): Result<CellValues, FolioCliError> => {
  if (value === undefined) return Result.ok(new Map());
  if (!isRecord(value))
    return Result.err(invalidInput("cells must map labels to text or runs."));
  const cells = new Map<string, InlineRun[]>();
  for (const [label, entry] of Object.entries(value)) {
    if (label.trim() === "")
      return Result.err(invalidInput("cells needs labels that are not blank."));
    const runs = runsFrom(entry, `cells.${label}`);
    if (runs.isErr()) return Result.err(runs.error);
    cells.set(label.trim(), runs.value);
  }
  return Result.ok(cells);
};

const cellText = (cell: XmlElement): string =>
  childElements(cell)
    .filter((child) => isW(child, "p"))
    .map(paragraphText)
    .join("\n")
    .trim();

/** Run properties that record review history, never copied to new runs. */
const REVISION_RUN_PROPERTIES = [
  "ins",
  "del",
  "moveFrom",
  "moveTo",
  "rPrChange",
];

type FillCellsOptions = {
  builder: BlockBuilder;
  /** The body blocks the template kept. */
  kept: readonly XmlElement[];
  cells: CellValues;
  overwrite: boolean;
  warnings: Set<string>;
};

/**
 * Write each value into the cell to the right of the kept body table cell
 * whose text is the label, keeping that cell's paragraph properties and
 * giving the new runs its paragraph mark's run properties (as typing into
 * the cell would). A label must name exactly one cell, and the cell it
 * fills must be empty unless `overwrite`.
 */
const fillCells = ({
  builder,
  kept,
  cells,
  overwrite,
  warnings,
}: FillCellsOptions): Result<number, FolioCliError> => {
  if (cells.size === 0) return Result.ok(0);
  const labelled = new Map<string, XmlElement[]>();
  for (const block of kept) {
    walkElements(block, (row) => {
      if (!isW(row, "tr")) return;
      const rowCells = childElements(row).filter((child) => isW(child, "tc"));
      for (const [index, cell] of rowCells.entries()) {
        const text = cellText(cell);
        if (!cells.has(text)) continue;
        const target = rowCells[index + 1];
        const found = labelled.get(text) ?? [];
        // A label cell without a cell to its right fills nothing.
        if (target !== undefined) found.push(target);
        labelled.set(text, found);
      }
    });
  }
  for (const [label, runs] of cells) {
    const targets = labelled.get(label) ?? [];
    if (targets.length === 0)
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.notFound,
          message: `No kept table cell reads ${JSON.stringify(label)} with a cell to its right.`,
        }),
      );
    if (targets.length > 1)
      return Result.err(
        invalidInput(
          `${String(targets.length)} kept table cells read ${JSON.stringify(label)}; a label must name one cell.`,
        ),
      );
    const [target] = targets;
    if (target === undefined) continue;
    if (cellText(target) !== "" && !overwrite)
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.operationRejected,
          message: `The cell after ${JSON.stringify(label)} is not empty.`,
          hint: "Pass overwriteCells to replace its text.",
        }),
      );
    const paragraphs = childElements(target).filter((child) => isW(child, "p"));
    const first = paragraphs.at(0);
    const written = paragraphElement(
      { ...builder, body: target },
      { runs, warnings },
    );
    const content = childElements(written).filter(
      (child) => !isW(child, "pPr"),
    );
    if (first === undefined) {
      target.elements = [...(target.elements ?? []), written];
      continue;
    }
    const properties = childElements(first).find((child) => isW(child, "pPr"));
    const mark = childElements(
      childElements(properties ?? {}).find((child) => isW(child, "rPr")) ?? {},
    ).filter(
      (child) => !REVISION_RUN_PROPERTIES.some((name) => isW(child, name)),
    );
    for (const run of content) {
      if (!isW(run, "r") || mark.length === 0) continue;
      let runProperties = childElements(run).find((child) => isW(child, "rPr"));
      if (runProperties === undefined) {
        runProperties = createWElement(run, "rPr");
        runProperties.elements = [];
        run.elements = [runProperties, ...(run.elements ?? [])];
      }
      for (const property of mark) {
        if (
          childElements(runProperties).some(
            (child) =>
              localNameOf(child.name ?? "") ===
              localNameOf(property.name ?? ""),
          )
        )
          continue;
        insertChildInOrder(
          runProperties,
          cloneElement(property),
          RUN_PROPERTIES,
        );
      }
    }
    first.elements = [
      ...(properties === undefined ? [] : [properties]),
      ...content,
    ];
    if (overwrite)
      target.elements = (target.elements ?? []).filter(
        (child) =>
          child.type !== "element" || !isW(child, "p") || child === first,
      );
  }
  return Result.ok(cells.size);
};

/**
 * Read each image block's file into the package: a part under the main
 * document's `media/` folder, typed by an extension `Default`, and an image
 * relationship from the main document. A file named twice is embedded once.
 */
const placeImages = async (
  pkg: OoxmlPackage,
  main: string,
  blocks: readonly ContentBlock[],
): Promise<Result<Map<ContentBlock, PlacedImage>, FolioCliError>> => {
  const placed = new Map<ContentBlock, PlacedImage>();
  const byFile = new Map<string, PlacedImage>();
  const folder = path.posix.join(path.posix.dirname(main), "media");
  let index = 1;
  for (const block of blocks) {
    if (block.type !== "image") continue;
    const known = byFile.get(block.path);
    if (known !== undefined) {
      placed.set(block, known);
      continue;
    }
    const read = await Result.tryPromise(() => readFile(block.path));
    if (read.isErr())
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.notFound,
          message: `The image ${block.path} could not be read.`,
        }),
      );
    const media = imageMediaOf(new Uint8Array(read.value));
    if (typeof media === "string")
      return Result.err(
        invalidInput(
          `The image ${block.path} cannot be placed: ${media}.`,
          "An image block takes a PNG or JPEG file.",
        ),
      );
    let part = "";
    do {
      part = `${folder}/folio-image-${String(index)}.${media.format}`;
      index += 1;
    } while (pkg.find(part) !== undefined);
    const created = pkg.createBinary(part, media.bytes);
    if (created.isErr()) return Result.err(created.error);
    const typed = pkg.ensureDefault(
      media.format,
      IMAGE_CONTENT_TYPES[media.format],
    );
    if (typed.isErr()) return Result.err(typed.error);
    const related = pkg.relate(main, RELATIONSHIP_TYPES.image, part);
    if (related.isErr()) return Result.err(related.error);
    const image = { media, relationshipId: related.value };
    byFile.set(block.path, image);
    placed.set(block, image);
  }
  return Result.ok(placed);
};

/** Fresh `wp:docPr` ids, above every one the package's stories use. */
const drawingIds = (
  pkg: OoxmlPackage,
  parts: readonly string[],
): (() => number) => {
  const ids: number[] = [];
  for (const part of parts) {
    const root = pkg.root(part);
    if (root.isErr() || root.value === null) continue;
    walkElements(root.value, (element) => {
      if (localNameOf(element.name ?? "") !== "docPr") return;
      const id = Number(element.attributes?.["id"]);
      if (Number.isInteger(id)) ids.push(id);
    });
  }
  let highest = maxOf(ids, 0);
  return () => {
    highest += 1;
    return highest;
  };
};

/** Build the document the arguments describe from the template package. */
export const fillTemplate = async (
  pkg: OoxmlPackage,
  args: Readonly<Record<string, unknown>>,
  reviewer: FolioDocxReviewer,
): Promise<Result<FillReport, FolioCliError>> => {
  const {
    markdown,
    blocks: blockList,
    keepUntil,
    keepFrom,
    overwriteCells,
    unhighlight,
  } = args;
  if ((markdown === undefined) === (blockList === undefined)) {
    return Result.err(
      invalidInput("Give the content as markdown or as blocks, exactly one."),
    );
  }
  if (markdown !== undefined && typeof markdown !== "string")
    return Result.err(invalidInput("markdown must be text."));
  if (
    keepUntil !== undefined &&
    (typeof keepUntil !== "string" || keepUntil === "")
  )
    return Result.err(invalidInput("keepUntil must be a block id or text."));
  if (
    keepFrom !== undefined &&
    (typeof keepFrom !== "string" || keepFrom === "")
  )
    return Result.err(invalidInput("keepFrom must be a block id or text."));
  const warnings = new Set<string>();
  const blocks =
    typeof markdown === "string"
      ? blocksFromMarkdown(markdown)
      : blocksFromList(blockList, warnings);
  if (blocks.isErr()) return Result.err(blocks.error);
  const styles = styleMap(args["styles"]);
  if (styles.isErr()) return Result.err(styles.error);
  const definitions = styleDefinitionsFrom(args["defineStyles"]);
  if (definitions.isErr()) return Result.err(definitions.error);
  const fields = stringMap(args["fields"], "fields");
  if (fields.isErr()) return Result.err(fields.error);
  const replacements = stringMap(args["replaceText"], "replaceText");
  if (replacements.isErr()) return Result.err(replacements.error);
  const cells = cellValuesFrom(args["cells"]);
  if (cells.isErr()) return Result.err(cells.error);
  if (overwriteCells !== undefined && typeof overwriteCells !== "boolean")
    return Result.err(invalidInput("overwriteCells must be true or false."));
  const { lang } = args;
  if (lang !== undefined && !isLanguageTag(lang))
    return Result.err(
      invalidInput(
        `lang must be a language tag such as cs-CZ or en-GB; got ${JSON.stringify(lang)}.`,
      ),
    );
  if (unhighlight !== undefined && typeof unhighlight !== "boolean")
    return Result.err(invalidInput("unhighlight must be true or false."));

  const main = mainDocumentPart(pkg);
  if (main.isErr()) return Result.err(main.error);
  if (main.value === null)
    return Result.err(
      cliError({
        code: FOLIO_CLI_ERROR_CODES.invalidDocument,
        message: "The template has no main document.",
      }),
    );
  const document = pkg.root(main.value);
  if (document.isErr()) return Result.err(document.error);
  const body = childElements(document.value ?? {}).find((child) =>
    isW(child, "body"),
  );
  if (body === undefined)
    return Result.err(
      cliError({
        code: FOLIO_CLI_ERROR_CODES.invalidDocument,
        message: "The template has no body.",
      }),
    );
  // The output is a document, whatever the template's own type.
  const mainType = TEMPLATE_MAIN_TYPES.get(pkg.contentType(main.value) ?? "");
  if (mainType !== undefined) {
    const retyped = pkg.setContentType(main.value, mainType);
    if (retyped.isErr()) return Result.err(retyped.error);
  }
  const relationships = pkg.relationships(main.value);
  if (relationships.isErr()) return Result.err(relationships.error);
  const related = (type: string): XmlElement | null => {
    const part = relationships.value.find(
      (relationship) => relationship.type === type,
    )?.part;
    if (part === undefined || part === null) return null;
    const root = pkg.root(part);
    return root.isOk() ? root.value : null;
  };
  if (definitions.value.size > 0) {
    const defined = defineStyles(
      pkg,
      main.value,
      definitions.value,
      body.namespaceUri === STRICT_WORDPROCESSINGML,
    );
    if (defined.isErr()) return Result.err(defined.error);
  }
  const facts = templateFacts(
    related(RELATIONSHIP_TYPES.styles),
    related(RELATIONSHIP_TYPES.numbering),
    related(RELATIONSHIP_TYPES.theme),
  );
  const checked = checkReferences(blocks.value, styles.value, facts);
  if (checked.isErr()) return Result.err(checked.error);

  // The body's blocks, without the final section properties.
  const children = body.elements ?? [];
  const blockIndexes = children.flatMap((child, index) =>
    child.type === "element" && !isW(child, "sectPr") ? [index] : [],
  );
  const headings = new Set(
    reviewer
      .snapshot()
      .blocks.filter(
        (block) => block.kind === "heading" && block.table === undefined,
      )
      .map(({ id }) => id.toUpperCase()),
  );
  let frontEnd: number;
  if (typeof keepUntil === "string") {
    const at = blockIndexes.findIndex((index) => {
      const child = children[index];
      return child !== undefined && matchesBoundary(child, keepUntil);
    });
    if (at === -1)
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.notFound,
          message: `No template block matches keepUntil ${JSON.stringify(keepUntil)}.`,
        }),
      );
    frontEnd = at + 1;
  } else {
    const at = blockIndexes.findIndex((index) => {
      const child = children[index];
      const id =
        child !== undefined && isW(child, "p") ? paraIdOf(child) : undefined;
      return id !== undefined && headings.has(id);
    });
    if (at === -1) {
      const opening = reviewer
        .snapshot()
        .blocks.filter(
          (block) =>
            block.kind !== "diagnostic" &&
            block.table === undefined &&
            block.text.trim() !== "",
        )
        .slice(0, FRONT_MATTER_SHOWN)
        .map(({ id, text }) => {
          const shown = sliceText({
            text,
            units: "graphemes",
            end: HINT_TEXT_GRAPHEMES,
          });
          return `[${id}] ${JSON.stringify(shown === text ? text : `${shown}…`)}`;
        });
      const example = opening.at(-1)?.replace(/^\[[^\]]+\] /u, "") ?? '"…"';
      return Result.err(
        invalidInput(
          "The template has no heading to keep the front matter up to.",
          `Pass keepUntil with the id or text of the last block to keep, for example --keep-until ${example}.${opening.length === 0 ? "" : ` The body opens with ${opening.join(", ")}.`}`,
        ),
      );
    }
    frontEnd = at;
  }
  let tailStart = blockIndexes.length;
  if (typeof keepFrom === "string") {
    const at = blockIndexes.findIndex((index, position) => {
      const child = children[index];
      return (
        position >= frontEnd &&
        child !== undefined &&
        matchesBoundary(child, keepFrom)
      );
    });
    if (at === -1)
      return Result.err(
        cliError({
          code: FOLIO_CLI_ERROR_CODES.notFound,
          message: `No template block after the kept front matter matches keepFrom ${JSON.stringify(keepFrom)}.`,
        }),
      );
    tailStart = at;
  }

  const removedIndexes = new Set(blockIndexes.slice(frontEnd, tailStart));
  const removedSections = [...removedIndexes].reduce(
    (count, index) => count + sectionBreaksIn(children[index]),
    0,
  );
  if (removedSections > 0) {
    warnings.add(
      `${String(removedSections)} section break${removedSections === 1 ? "" : "s"} in the replaced body went with it.`,
    );
  }

  // The content goes before the first block not kept in front, or before
  // the final section properties when every block is kept.
  const anchor =
    frontEnd < blockIndexes.length
      ? (blockIndexes[frontEnd] ?? children.length)
      : (blockIndexes.at(-1) ?? -1) + 1;
  const stories = storyParts(pkg);
  if (stories.isErr()) return Result.err(stories.error);
  const section = contentSection(children, anchor, removedIndexes);
  let notes: NoteSink | null = null;
  if (
    contentHasNotes(blocks.value) ||
    [...cells.value.values()].some((runs) =>
      runs.some((run) => run.kind === "footnote"),
    )
  ) {
    const sink = noteSink(pkg, main.value, body, facts, styles.value);
    if (sink.isErr()) return Result.err(sink.error);
    notes = sink.value;
  }
  const numbering = relatedRoot(pkg, main.value, RELATIONSHIP_TYPES.numbering);
  if (numbering.isErr()) return Result.err(numbering.error);
  const images = await placeImages(pkg, main.value, blocks.value);
  if (images.isErr()) return Result.err(images.error);
  const builder: BlockBuilder = {
    body,
    w14Prefix: w14PrefixOf(document.value ?? {}),
    nextParaId: paragraphIds(pkg, stories.value),
    facts,
    styles: styles.value,
    textWidth: textWidthOf(section),
    textHeight: textHeightOf(section),
    tables: 0,
    keptTableLooks: keptTableLooks(children, removedIndexes),
    references: referenceBookkeeping(pkg, stories.value),
    notes,
    numbering: {
      root: numbering.value?.root ?? null,
      restarted: new Map(),
      touched: false,
    },
    images: images.value,
    nextDrawingId: drawingIds(pkg, stories.value),
    strict: body.namespaceUri === STRICT_WORDPROCESSINGML,
  };
  const inserted: XmlElement[] = [];
  let spaceOwed = 0;
  for (const block of blocks.value) {
    const elements = blockElements(builder, block, warnings);
    const first = elements.at(0);
    // Space a block states before itself wins over the table's.
    if (
      spaceOwed > 0 &&
      first !== undefined &&
      isW(first, "p") &&
      !statesSpaceBefore(block)
    )
      spaceAboveParagraph(builder, first, spaceOwed);
    spaceOwed = block.type === "table" ? spaceAfterTable(builder, block) : 0;
    const last = elements.at(-1);
    // A table after a numbered paragraph (not a heading) lines up with its text.
    builder.listIndent =
      block.type !== "heading" && last !== undefined && isW(last, "p")
        ? listTextIndent(builder, last)
        : undefined;
    inserted.push(...elements);
  }
  const rebuilt: XmlElement[] = [];
  for (const [index, child] of children.entries()) {
    if (index === anchor) rebuilt.push(...inserted);
    if (!removedIndexes.has(index)) rebuilt.push(child);
  }
  if (anchor >= children.length) {
    const final = rebuilt.findIndex((child) => isW(child, "sectPr"));
    rebuilt.splice(final === -1 ? rebuilt.length : final, 0, ...inserted);
  }
  body.elements = rebuilt;
  pkg.touch(main.value);
  if (lang !== undefined) {
    // The inserted runs, and the footnotes they call, state the language
    // rather than inherit the template's defaults.
    const noteIds = new Set<string>();
    for (const element of inserted) {
      markLanguage(element, lang);
      walkElements(element, (node) => {
        const id = isW(node, "footnoteReference")
          ? wAttribute(node, "id")
          : undefined;
        if (id !== undefined) noteIds.add(id);
      });
    }
    for (const note of childElements(notes?.root ?? {})) {
      const id = wAttribute(note, "id");
      if (isW(note, "footnote") && id !== undefined && noteIds.has(id))
        markLanguage(note, lang);
    }
  }
  if (builder.numbering.touched && numbering.value !== null)
    pkg.touch(numbering.value.part);

  const filledCells = fillCells({
    builder,
    kept: children.filter((_, index) => !removedIndexes.has(index)),
    cells: cells.value,
    overwrite: overwriteCells === true,
    warnings,
  });
  if (filledCells.isErr()) return Result.err(filledCells.error);
  const resolved = await resolveReferences(
    pkg,
    main.value,
    body,
    builder.references,
    warnings,
  );
  if (resolved.isErr()) return Result.err(resolved.error);
  if (notes !== null) {
    const notesPart = relatedRoot(
      pkg,
      main.value,
      RELATIONSHIP_TYPES.footnotes,
    );
    if (notesPart.isOk() && notesPart.value !== null)
      pkg.touch(notesPart.value.part);
  }

  const counts: Record<string, number> = {};
  const unhighlighted = unhighlight === true ? { runs: 0 } : undefined;
  for (const part of stories.value) {
    const root = pkg.root(part);
    if (root.isErr()) return Result.err(root.error);
    if (root.value === null) continue;
    if (
      fillText(
        root.value,
        fields.value,
        replacements.value,
        counts,
        unhighlighted,
      )
    )
      pkg.touch(part);
  }
  for (const key of [...fields.value.keys(), ...replacements.value.keys()]) {
    if (counts[key] === undefined) {
      counts[key] = 0;
      warnings.add(`${JSON.stringify(key)} filled nothing.`);
    }
  }
  return Result.ok({
    kept: { front: frontEnd, tail: blockIndexes.length - tailStart },
    removed: removedIndexes.size,
    inserted: inserted.length,
    fields: counts,
    ...(unhighlighted !== undefined && { unhighlighted: unhighlighted.runs }),
    warnings: [...warnings],
  });
};
