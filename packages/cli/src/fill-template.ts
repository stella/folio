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

import {
  type BlockContent,
  compileMarkdownToContent,
  type ParagraphContent,
} from "@stll/docx-core";
import { SEQUENCE_CHILDREN } from "@stll/docx-core/schema";
import type { FolioDocxReviewer } from "@stll/folio-core/server";

import { cliError, FOLIO_CLI_ERROR_CODES, type FolioCliError } from "./errors";
import { maxOf } from "./extremes";
import {
  attributeNamespace,
  childElements,
  createWElement,
  insertChildInOrder,
  isW,
  localNameOf,
  mainDocumentPart,
  type OoxmlPackage,
  RELATIONSHIP_TYPES,
  storyParts,
  walkElements,
  wAttribute,
  WORDPROCESSINGML,
  type XmlElement,
} from "./ooxml-package";
import { paragraphText, replaceParagraphText } from "./paragraph-text";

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
] as const;

type Construct = (typeof CONTENT_CONSTRUCTS)[number];

const HEADING_CONSTRUCTS = ["h1", "h2", "h3", "h4", "h5", "h6"] as const;

/** How one construct is styled: a paragraph (or table) style, and numbering. */
type ConstructStyle = { style?: string; numId?: number; level?: number };

type InlineRun = { text: string; bold?: boolean; italic?: boolean };

/** One block of content, whatever form it arrived in. */
type ContentBlock =
  | { type: "heading"; level: number; runs: InlineRun[] }
  | {
      type: "paragraph" | "numberedParagraph" | "quote";
      runs: InlineRun[];
      style?: string;
    }
  | { type: "list"; ordered: boolean; level: number; runs: InlineRun[] }
  | {
      type: "table";
      rows: InlineRun[][][];
      header: boolean;
      /** Relative column widths, when the content states them. */
      widths?: readonly number[];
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
  warnings: string[];
};

const PARAGRAPH_PROPERTIES = SEQUENCE_CHILDREN["paragraph-properties"];
const W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const STRICT_WORDPROCESSINGML =
  "http://purl.oclc.org/ooxml/wordprocessingml/main";
/** Text width when the final section states no page size: A4 with 1 in margins. */
const DEFAULT_TEXT_WIDTH = 9026;
/** Font size, in half-points, when the template states none. */
const DEFAULT_FONT_HALF_POINTS = 22;
/** A cell's default left and right margins together, in twentieths of a point. */
const CELL_PADDING = 216;
/** Longer words break inside a cell rather than widen its column further. */
const MAX_WORD_MEASURE = 24;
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
    const { style, numId, level } = entry;
    if (
      (style !== undefined && typeof style !== "string") ||
      (numId !== undefined && !Number.isInteger(numId)) ||
      (level !== undefined && !Number.isInteger(level))
    ) {
      return Result.err(
        invalidInput(
          `styles.${key} takes { style?: string, numId?: integer, level?: integer }.`,
        ),
      );
    }
    map.set(key, {
      ...(typeof style === "string" && { style }),
      ...(typeof numId === "number" && { numId }),
      ...(typeof level === "number" && { level }),
    });
  }
  return Result.ok(map);
};

const runsFrom = (
  value: unknown,
  where: string,
): Result<InlineRun[], FolioCliError> => {
  if (typeof value === "string") return Result.ok([{ text: value }]);
  if (!Array.isArray(value))
    return Result.err(invalidInput(`${where} needs text or runs.`));
  const runs: InlineRun[] = [];
  for (const run of value) {
    if (typeof run === "string") {
      runs.push({ text: run });
      continue;
    }
    if (!isRecord(run) || typeof run["text"] !== "string")
      return Result.err(
        invalidInput(
          `${where}: each run is a string or { text, bold?, italic? }.`,
        ),
      );
    runs.push({
      text: run["text"],
      ...(run["bold"] === true && { bold: true }),
      ...(run["italic"] === true && { italic: true }),
    });
  }
  return Result.ok(runs);
};

const BLOCK_TYPES = [
  "heading",
  "paragraph",
  "numberedParagraph",
  "quote",
  "bullet",
  "numbered",
  "table",
] as const;

const isBlockType = (value: unknown): value is (typeof BLOCK_TYPES)[number] =>
  BLOCK_TYPES.some((type) => type === value);

/** The JSON block list form of the content. */
const blocksFromList = (
  value: unknown,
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
      blocks.push({
        type: "table",
        rows: parsedRows,
        header: block["header"] === true,
        ...(Array.isArray(widths) && {
          widths: widths.filter((width) => typeof width === "number"),
        }),
      });
      continue;
    }
    const runs = runsFrom(block["runs"] ?? block["text"], where);
    if (runs.isErr()) return Result.err(runs.error);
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
        blocks.push({ type, level, runs: runs.value });
        break;
      case "bullet":
      case "numbered":
        blocks.push({
          type: "list",
          ordered: type === "numbered",
          level,
          runs: runs.value,
        });
        break;
      default: {
        const style = block["style"];
        if (style !== undefined && typeof style !== "string")
          return Result.err(invalidInput(`${where}.style must be a style id.`));
        blocks.push({
          type,
          runs: runs.value,
          ...(typeof style === "string" && { style }),
        });
      }
    }
  }
  return Result.ok(blocks);
};

/** Inline runs of compiled Markdown, flattening links to their text. */
const runsOfContent = (content: readonly ParagraphContent[]): InlineRun[] => {
  const runs: InlineRun[] = [];
  for (const item of content) {
    if (item.type === "hyperlink") {
      runs.push(...runsOfContent(item.children));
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
      text,
      ...(item.formatting?.bold === true && { bold: true }),
      ...(item.formatting?.italic === true && { italic: true }),
    });
  }
  return runs;
};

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
const blocksFromMarkdown = (markdown: string): ContentBlock[] => {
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
              inner.type === "paragraph" ? runsOfContent(inner.content) : [],
            ),
          ),
        ),
      };
    }
    if (block.type !== "paragraph") return null;
    const runs = runsOfContent(block.content);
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
  return compiled.flatMap((block) => {
    const converted = toBlock(block);
    return converted === null ? [] : [converted];
  });
};

// --- the template ------------------------------------------------------------------

type TemplateFacts = {
  paragraphStyles: ReadonlySet<string>;
  tableStyles: ReadonlySet<string>;
  numIds: ReadonlySet<number>;
  /** Each table style's paragraph alignment, indents and spacing, inherited ones included. */
  tableParagraphLooks: ReadonlyMap<string, readonly PropertyLook[]>;
  /** The default paragraph font size, in half-points. */
  fontHalfPoints: number;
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
  name: (typeof TABLE_PARAGRAPH_LOOK)[number];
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

const templateFacts = (
  styles: XmlElement | null,
  numbering: XmlElement | null,
): TemplateFacts => {
  const paragraphStyles = new Set<string>();
  const tableStyles = new Set<string>();
  const byId = new Map<string, XmlElement>();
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
    if (type === "paragraph") {
      paragraphStyles.add(id);
      const isDefault = wAttribute(style, "default");
      if (isDefault === "1" || isDefault === "true") defaultParagraph = style;
    }
    if (type === "table") tableStyles.add(id);
  }
  const numIds = new Set<number>();
  for (const instance of childElements(numbering ?? {})) {
    if (isW(instance, "num")) numIds.add(Number(wAttribute(instance, "numId")));
  }
  return {
    paragraphStyles,
    tableStyles,
    numIds,
    tableParagraphLooks: new Map(
      [...tableStyles].map((id) => [id, tableParagraphLook(byId, id)]),
    ),
    fontHalfPoints:
      fontSizeIn(defaultParagraph) ??
      fontSizeIn(docDefaults) ??
      DEFAULT_FONT_HALF_POINTS,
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

type BlockBuilder = {
  body: XmlElement;
  w14Prefix: string | undefined;
  nextParaId: () => string;
  facts: TemplateFacts;
  styles: ReadonlyMap<Construct, ConstructStyle>;
  textWidth: number;
  /** The look of the first kept template table of each table style ("" for none). */
  keptTableLooks: ReadonlyMap<string, TableLookFlags>;
};

const runElement = (builder: BlockBuilder, run: InlineRun): XmlElement => {
  const element = createWElement(builder.body, "r");
  const children: XmlElement[] = [];
  if (run.bold === true || run.italic === true) {
    const properties = createWElement(element, "rPr");
    properties.elements = [
      ...(run.bold === true ? [createWElement(properties, "b")] : []),
      ...(run.italic === true ? [createWElement(properties, "i")] : []),
    ];
    children.push(properties);
  }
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
    const text = createWElement(element, "t");
    text.attributes = { "xml:space": "preserve" };
    text.elements = [{ type: "text", text: piece }];
    children.push(text);
  }
  element.elements = children;
  return element;
};

type ParagraphOptions = {
  style?: string | undefined;
  numbering?: { numId: number; level: number } | undefined;
  /** Direct paragraph properties, such as a table cell's alignment. */
  look?: readonly PropertyLook[] | undefined;
  runs: readonly InlineRun[];
};

const paragraphElement = (
  builder: BlockBuilder,
  { style, numbering, look = [], runs }: ParagraphOptions,
): XmlElement => {
  const paragraph = createWElement(builder.body, "p");
  if (builder.w14Prefix !== undefined) {
    paragraph.attributes = {
      [`${builder.w14Prefix}:paraId`]: builder.nextParaId(),
    };
  }
  const children: XmlElement[] = [];
  if (style !== undefined || numbering !== undefined || look.length > 0) {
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
    children.push(properties);
  }
  for (const run of runs) children.push(runElement(builder, run));
  paragraph.elements = children;
  return paragraph;
};

const cellText = (runs: readonly InlineRun[]): string =>
  runs.map(({ text }) => text).join("");

const total = (values: readonly number[]): number =>
  values.reduce((sum, value) => sum + value, 0);

/** Shares of `available`, with every column held at least at its minimum. */
const sharesAboveMinima = (
  shares: readonly number[],
  minima: readonly number[],
  available: number,
): number[] => {
  const held = new Set<number>();
  let widths: number[] = [];
  for (let round = 0; round <= shares.length; round += 1) {
    const room = available - total(minima.filter((_, i) => held.has(i)));
    const free = total(shares.filter((_, i) => !held.has(i)));
    widths = shares.map((share, i) =>
      held.has(i) ? (minima[i] ?? 0) : (room * share) / free,
    );
    const below = widths.flatMap((width, i) =>
      !held.has(i) && width < (minima[i] ?? 0) ? [i] : [],
    );
    if (below.length === 0) break;
    for (const i of below) held.add(i);
  }
  return widths;
};

/** Capitals, digits and wide signs set about 1.4 times an average character. */
const WIDE_CHARACTER = /[\p{Lu}\p{Nd}%&@#—]/u;

/** A text's width in average characters. */
const measure = (text: string): number => {
  let width = 0;
  for (const character of text)
    width += WIDE_CHARACTER.test(character) ? 1.4 : 1;
  return width;
};

/**
 * Column widths, in twentieths of a point, that sum to `available`. Each
 * column gets at least room for its longest word while the minima fit; the
 * rest follows the stated relative widths, or else (as browsers lay out
 * automatic tables) how much more room each column's longest line wants.
 */
export const tableColumnWidths = (
  texts: readonly (readonly string[])[],
  columns: number,
  available: number,
  charWidth: number,
  relative?: readonly number[],
): number[] => {
  const minima: number[] = [];
  const maxima: number[] = [];
  for (let column = 0; column < columns; column += 1) {
    let word = 1;
    let line = 1;
    for (const row of texts) {
      const text = row[column] ?? "";
      for (const piece of text.split("\n"))
        line = Math.max(line, measure(piece));
      for (const token of text.split(/\s+/u))
        word = Math.max(word, Math.min(measure(token), MAX_WORD_MEASURE));
    }
    minima.push(word * charWidth + CELL_PADDING);
    maxima.push(Math.max(line, word) * charWidth + CELL_PADDING);
  }
  const minimum = total(minima);
  const maximum = total(maxima);
  let widths: number[];
  if (minimum >= available) {
    widths = minima.map((width) => (available * width) / minimum);
  } else if (relative?.length === columns) {
    widths = sharesAboveMinima(relative, minima, available);
  } else if (maximum <= available) {
    widths = maxima.map((width) => (available * width) / maximum);
  } else {
    widths = minima.map(
      (width, i) =>
        width +
        ((available - minimum) * ((maxima[i] ?? width) - width)) /
          (maximum - minimum),
    );
  }
  const rounded = widths.map((width) => Math.max(1, Math.floor(width)));
  const widest = rounded.indexOf(maxOf(rounded));
  rounded[widest] = (rounded[widest] ?? 0) + available - total(rounded);
  return rounded;
};

/**
 * The table's `w:tblLook`. Without one, each reader picks its own look:
 * some apply none of the table style's conditional formatting, others turn
 * on first row and first column formatting even for a table with no header
 * row. The flags follow a kept template table of the same style, else the
 * style's own look, else {@link DEFAULT_TABLE_LOOK}; first row formatting
 * is on exactly when the table has a header row.
 */
const tableLookElement = (
  builder: BlockBuilder,
  properties: XmlElement,
  style: string | undefined,
  header: boolean,
): XmlElement => {
  const flags: TableLookFlags = {
    ...(builder.keptTableLooks.get(style ?? "") ??
      (style === undefined
        ? undefined
        : builder.facts.tableStyleLooks.get(style)) ??
      DEFAULT_TABLE_LOOK),
    firstRow: header,
  };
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

const tableElement = (
  builder: BlockBuilder,
  block: Extract<ContentBlock, { type: "table" }>,
): XmlElement => {
  const table = createWElement(builder.body, "tbl");
  const columns = maxOf(
    block.rows.map((row) => row.length),
    1,
  );
  const style = builder.styles.get("table")?.style;
  const widths = tableColumnWidths(
    block.rows.map((row) => row.map(cellText)),
    columns,
    builder.textWidth,
    // An average character is about half the font size wide.
    builder.facts.fontHalfPoints * 5,
    block.widths,
  );
  // Cell text takes the mapped table text style, or else the table style's
  // own alignment, indents and spacing, never the body text's.
  const textStyle = builder.styles.get("tableText");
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
  properties.elements = [
    ...(style === undefined
      ? []
      : [createWElement(properties, "tblStyle", { val: style })]),
    createWElement(properties, "tblW", { w: "5000", type: "pct" }),
  ];
  const tableLook = tableLookElement(builder, properties, style, block.header);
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
    properties.elements.push(borders);
  }
  properties.elements.push(tableLook);
  const grid = createWElement(table, "tblGrid");
  grid.elements = widths.map((width) =>
    createWElement(grid, "gridCol", { w: String(width) }),
  );
  const rows = block.rows.map((cells, index) => {
    const row = createWElement(table, "tr");
    row.elements = [];
    if (index === 0 && block.header) {
      const rowProperties = createWElement(row, "trPr");
      rowProperties.elements = [createWElement(rowProperties, "tblHeader")];
      row.elements.push(rowProperties);
    }
    for (let column = 0; column < columns; column += 1) {
      const cell = createWElement(row, "tc");
      const cellProperties = createWElement(cell, "tcPr");
      cellProperties.elements = [
        createWElement(cellProperties, "tcW", {
          w: String(widths[column] ?? 0),
          type: "dxa",
        }),
      ];
      cell.elements = [
        cellProperties,
        paragraphElement(builder, {
          style: textStyle?.style,
          numbering:
            textStyle?.numId === undefined
              ? undefined
              : { numId: textStyle.numId, level: textStyle.level ?? 0 },
          look,
          runs: cells[column] ?? [],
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

const blockElements = (
  builder: BlockBuilder,
  block: ContentBlock,
  warnings: Set<string>,
): XmlElement => {
  switch (block.type) {
    case "table":
      return tableElement(builder, block);
    case "heading": {
      const styled = resolvedStyle(
        builder,
        HEADING_CONSTRUCTS[block.level - 1] ?? "h1",
        `Heading${String(block.level)}`,
      );
      return paragraphElement(builder, {
        style: styled.style,
        numbering:
          styled.numId === undefined
            ? undefined
            : { numId: styled.numId, level: styled.level ?? 0 },
        runs: block.runs,
      });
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
      return paragraphElement(builder, {
        style: styled.style,
        numbering:
          styled.numId === undefined
            ? undefined
            : { numId: styled.numId, level: (styled.level ?? 0) + block.level },
        runs: block.runs,
      });
    }
    case "paragraph":
    case "numberedParagraph":
    case "quote": {
      const styled = resolvedStyle(
        builder,
        block.type,
        block.type === "quote" ? "Quote" : undefined,
      );
      return paragraphElement(builder, {
        style: block.style ?? styled.style,
        numbering:
          styled.numId === undefined
            ? undefined
            : { numId: styled.numId, level: styled.level ?? 0 },
        runs: block.runs,
      });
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
    const known =
      construct === "table" ? facts.tableStyles : facts.paragraphStyles;
    if (style !== undefined && !known.has(style)) {
      return Result.err(
        invalidInput(
          `styles.${construct} names ${JSON.stringify(style)}, which the template defines no ${construct === "table" ? "table" : "paragraph"} style for.`,
        ),
      );
    }
    if (numId !== undefined && !facts.numIds.has(numId)) {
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

/** Fill `{{name}}` fields and exact-text replacements in every paragraph of a part. */
const fillText = (
  root: XmlElement,
  fields: ReadonlyMap<string, string>,
  replacements: ReadonlyMap<string, string>,
  counts: Record<string, number>,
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
    if (replaceParagraphText(paragraph, edits) > 0) changed = true;
    for (const { key } of edits) counts[key] = (counts[key] ?? 0) + 1;
  });
  return changed;
};

/** Build the document the arguments describe from the template package. */
export const fillTemplate = (
  pkg: OoxmlPackage,
  args: Readonly<Record<string, unknown>>,
  reviewer: FolioDocxReviewer,
): Result<FillReport, FolioCliError> => {
  const { markdown, blocks: blockList, keepUntil, keepFrom } = args;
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
  const blocks =
    typeof markdown === "string"
      ? Result.ok(blocksFromMarkdown(markdown))
      : blocksFromList(blockList);
  if (blocks.isErr()) return Result.err(blocks.error);
  const styles = styleMap(args["styles"]);
  if (styles.isErr()) return Result.err(styles.error);
  const fields = stringMap(args["fields"], "fields");
  if (fields.isErr()) return Result.err(fields.error);
  const replacements = stringMap(args["replaceText"], "replaceText");
  if (replacements.isErr()) return Result.err(replacements.error);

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
  const facts = templateFacts(
    related(RELATIONSHIP_TYPES.styles),
    related(RELATIONSHIP_TYPES.numbering),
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
      return Result.err(
        invalidInput(
          "The template has no heading to keep the front matter up to.",
          "Pass keepUntil with the id or text of the last block to keep.",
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

  const warnings = new Set<string>();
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
  const builder: BlockBuilder = {
    body,
    w14Prefix: Object.entries(document.value?.attributes ?? {})
      .find(
        ([attribute, value]) => attribute.startsWith("xmlns:") && value === W14,
      )?.[0]
      .slice("xmlns:".length),
    nextParaId: paragraphIds(pkg, stories.value),
    facts,
    styles: styles.value,
    textWidth: textWidthOf(contentSection(children, anchor, removedIndexes)),
    keptTableLooks: keptTableLooks(children, removedIndexes),
  };
  const inserted = blocks.value.map((block) =>
    blockElements(builder, block, warnings),
  );
  const rebuilt: XmlElement[] = [];
  for (const [index, child] of children.entries()) {
    if (index === anchor) rebuilt.push(...inserted);
    if (!removedIndexes.has(index)) rebuilt.push(child);
  }
  if (anchor >= children.length) {
    const section = rebuilt.findIndex((child) => isW(child, "sectPr"));
    rebuilt.splice(section === -1 ? rebuilt.length : section, 0, ...inserted);
  }
  body.elements = rebuilt;
  pkg.touch(main.value);

  const counts: Record<string, number> = {};
  for (const part of stories.value) {
    const root = pkg.root(part);
    if (root.isErr()) return Result.err(root.error);
    if (root.value === null) continue;
    if (fillText(root.value, fields.value, replacements.value, counts))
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
    warnings: [...warnings],
  });
};
