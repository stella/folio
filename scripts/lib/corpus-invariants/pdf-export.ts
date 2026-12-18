/**
 * Every picture, shape and text run the layout places is drawn in the PDF, or
 * a reported failure says why it is not.
 *
 * The export reports what it cannot draw: `unsupported` on the display list for
 * a construct the builder could not turn into primitives, and on the writer
 * for an image the PDF cannot carry. A page that is missing paint without such
 * a report is the defect a reader cannot see coming, because a backend cannot
 * tell an empty region from an unimplemented one. This invariant reads the
 * layout as the source of what should be there and checks both hops of the
 * export against it:
 *
 * - layout to display list: each placed text run's characters are painted as
 *   glyphs inside its block's hit region (or an enclosing block's, for content
 *   a rotation or clip flattened), each picture's bytes are painted by an image
 *   primitive, each chart or diagram preview paints its backdrop, and a text
 *   box's fill and its outline each paint a primitive of their own in its
 *   region;
 * - display list to PDF: each page's content stream shows at least as many
 *   images, text runs and filled or stroked paths as the page's primitives
 *   ask for.
 *
 * An item missing from the display list counts as reported only when the
 * builder reported a construct that can drop that kind of item, on one of its
 * pages, naming that item: the same story and block, and the same run when the
 * report names one. A report about one picture or one text box excuses one
 * missing item; a report that a whole block was not painted (no measure, a
 * measure of another kind, a fragment kind with no builder) excuses what that
 * block holds. A report that names no item, such as one about page furniture,
 * excuses nothing in the body. An image missing from the PDF counts as
 * reported only when the writer reported that image.
 *
 * A layout the audit cannot enumerate fails rather than passing empty: no
 * pages, a fragment whose block the lookup lacks, or a page whose fragments
 * hold content the audit has no item kind for.
 *
 * Header, footer and note stories are not checked here: they reach the
 * builder as furniture rather than as layout fragments.
 */

import { panic, Result, TaggedError } from "better-result";
import { inflateSync } from "node:zlib";

import { ImageTable } from "@stll/folio-core/display-list/build/imagePrimitives";
import { PREVIEW_BACKGROUND } from "@stll/folio-core/display-list/build/previewPrimitives";
import type {
  DisplayColor,
  DisplayHitRegion,
  DisplayList,
  DisplayPrimitive,
  DisplayStoryRef,
  DisplayStrokePattern,
  DisplayUnsupported,
  DisplayUnsupportedRun,
} from "@stll/folio-core/display-list/types";
import {
  UNSUPPORTED_CONSTRUCT,
  type UnsupportedConstruct,
} from "@stll/folio-core/display-list/unsupportedConstructs";
import {
  writeDisplayListPdf,
  type WriteDisplayListPdfResult,
} from "@stll/folio-core/export-pdf";
import {
  DEFAULT_FIELD_LOCALE,
  DEFAULT_FIELD_TIME_ZONE,
} from "@stll/folio-core/fields/fieldClock";
import {
  layoutPageFieldContext,
  lineFieldText,
  type PageFieldContext,
  paintedFieldText,
} from "@stll/folio-core/fields/paintedFieldText";
import { buildSectionPageCounts } from "@stll/folio-core/fields/sectionPageCounts";
import { installHeadlessMeasureProvider } from "@stll/folio-core/fonts/headlessMeasure";
import { layoutHeadlessDisplayList } from "@stll/folio-core/headless-display-list";
import type { HeadlessLayoutResult } from "@stll/folio-core/headless-layout";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "@stll/folio-core/layout-engine/measure/measureProvider";
import { toPaintedText } from "@stll/folio-core/layout-engine/measure/textMeasurementPolicy";
import {
  type FieldRun,
  type FlowBlock,
  isFloatingImageRun,
  type Measure,
  type ParagraphBlock,
} from "@stll/folio-core/layout-engine/types";
import { presetDashForOutlineAttr } from "@stll/folio-core/types/documentEnumValues";

import { describeError, failureFromAssertion } from "../corpus-signature";
import {
  type CorpusEvaluatedOutcome,
  type CorpusInvariantInput,
  EXTENDED_CORPUS_INVARIANTS,
  FIXED_TIMESTAMP,
  NO_FONTS,
  type StageTimings,
  timeStage,
} from "./contract";

export const PDF_ITEM_KINDS = {
  picture: "picture",
  shape: "shape",
  text: "text",
} as const;

export type PdfItemKind = (typeof PDF_ITEM_KINDS)[keyof typeof PDF_ITEM_KINDS];

/** Which hop of the export lost the item. */
export const PDF_AUDIT_LAYERS = {
  displayList: "display-list",
  pdf: "pdf",
} as const;

export type PdfAuditLayer =
  (typeof PDF_AUDIT_LAYERS)[keyof typeof PDF_AUDIT_LAYERS];

const BODY_STORY: DisplayStoryRef = { kind: "body" };

/** Why the audit could not account for a whole layout or page. */
export const AUDIT_GAPS = {
  noPages: "no-pages",
  missingBlock: "missing-block",
  unenumeratedContent: "unenumerated-content",
} as const;

export type AuditGap =
  | { readonly kind: typeof AUDIT_GAPS.noPages }
  | {
      readonly kind: typeof AUDIT_GAPS.missingBlock;
      readonly pageIndex: number;
      readonly blockId: string;
    }
  | {
      readonly kind: typeof AUDIT_GAPS.unenumeratedContent;
      readonly pageIndex: number;
    };

export const describeAuditGap = (gap: AuditGap): string => {
  switch (gap.kind) {
    case AUDIT_GAPS.noPages:
      return "the layout has no pages";
    case AUDIT_GAPS.missingBlock:
      return `page ${String(gap.pageIndex + 1)} places block ${gap.blockId}, which the block lookup lacks`;
    case AUDIT_GAPS.unenumeratedContent:
      return `page ${String(gap.pageIndex + 1)} holds content the audit has no item for`;
    default: {
      const unreachable: never = gap;
      return panic(`unhandled audit gap: ${JSON.stringify(unreachable)}`);
    }
  }
};

/** One item drawn nowhere and reported by no failure. */
export type SilentDrop = {
  /** 0-based, as the layout and the display list number pages. */
  readonly pageIndex: number;
  readonly kind: PdfItemKind;
  readonly layer: PdfAuditLayer;
  /** What was dropped, in terms a reader can find in the document. */
  readonly item: string;
};

const BLOCK_CONSTRUCTS = [
  UNSUPPORTED_CONSTRUCT.missingBlock,
  UNSUPPORTED_CONSTRUCT.measureMismatch,
  UNSUPPORTED_CONSTRUCT.fragmentKind,
] as const;

/**
 * The shapes the audit expects. A text box's fill and outline are separate
 * paints, so each is its own item: a fill that survives cannot stand in for an
 * outline that did not.
 */
const SHAPE_ITEMS = {
  preview: "preview",
  textBoxFill: "textBoxFill",
  textBoxOutline: "textBoxOutline",
} as const;

type ShapeItem = (typeof SHAPE_ITEMS)[keyof typeof SHAPE_ITEMS];

/** The constructs whose report about an item can account for it missing. */
const ITEM_CONSTRUCTS = {
  [PDF_ITEM_KINDS.picture]: [
    UNSUPPORTED_CONSTRUCT.imageFormat,
    UNSUPPORTED_CONSTRUCT.imageSource,
  ],
  [PDF_ITEM_KINDS.text]: [],
  [SHAPE_ITEMS.preview]: [],
  [SHAPE_ITEMS.textBoxFill]: [
    UNSUPPORTED_CONSTRUCT.textBoxGradientFill,
    UNSUPPORTED_CONSTRUCT.unresolvedColor,
  ],
  [SHAPE_ITEMS.textBoxOutline]: [UNSUPPORTED_CONSTRUCT.unresolvedColor],
} as const satisfies Record<
  Exclude<PdfItemKind, typeof PDF_ITEM_KINDS.shape> | ShapeItem,
  readonly UnsupportedConstruct[]
>;

/**
 * Characters a comparison can expect on the page: no whitespace, no
 * default-ignorable code points (soft hyphens, joiners, bidi controls) and no
 * controls, none of which paints a glyph of its own.
 */
const UNPAINTED_CODE_POINT = /[\s\p{Default_Ignorable_Code_Point}\p{Cc}]/u;

/**
 * Upper case on both sides, because `w:caps` and small capitals paint a run's
 * text in another case than the model holds; upper rather than lower so that
 * `ß` and the `SS` it capitalises to compare equal. The painter's own text
 * substitutions apply first: it draws a no-break hyphen with the hyphen glyph.
 */
const comparableCodePoints = (text: string): string[] =>
  [...toPaintedText(text).normalize("NFC").toUpperCase()].filter(
    (codePoint) => !UNPAINTED_CODE_POINT.test(codePoint),
  );

const SNIPPET_CODE_POINTS = 40;

const snippetOf = (text: string): string => {
  const codePoints = [...text];
  return codePoints.length <= SNIPPET_CODE_POINTS
    ? text
    : `${codePoints.slice(0, SNIPPET_CODE_POINTS).join("")}…`;
};

const pmRangeOf = ({
  pmStart,
  pmEnd,
}: {
  pmStart?: number;
  pmEnd?: number;
}): string =>
  pmStart === undefined || pmEnd === undefined
    ? ""
    : `, model ${String(pmStart)}-${String(pmEnd)}`;

/** Where an item sits, in the terms a report names an item by. */
type ItemPlace = {
  readonly pages: ReadonlySet<number>;
  readonly story: DisplayStoryRef;
  /** Its own block first, then every enclosing block, innermost first. */
  readonly scopes: readonly string[];
  /** The run it is, for an item that is one run of a paragraph. */
  readonly run: DisplayUnsupportedRun | undefined;
  readonly item: string;
};

/** One item the layout placed, with the pages and blocks it belongs to. */
type PlacedItem = ItemPlace &
  (
    | {
        readonly kind: typeof PDF_ITEM_KINDS.text;
        readonly codePoints: readonly string[];
      }
    | { readonly kind: typeof PDF_ITEM_KINDS.picture; readonly src: string }
    | { readonly kind: typeof PDF_ITEM_KINDS.shape; readonly shape: ShapeItem }
  );

/** Each page's field context, by page index, as the builder paints with it. */
type PageContexts = ReadonlyMap<number, PageFieldContext>;

type BlockVisit = {
  readonly pages: ReadonlySet<number>;
  readonly story: DisplayStoryRef;
  readonly pageContexts: PageContexts;
  /** Enclosing blocks, innermost first. */
  readonly enclosing: readonly string[];
  readonly into: PlacedItem[];
};

const runOf = ({
  pmStart,
  pmEnd,
}: {
  pmStart?: number;
  pmEnd?: number;
}): DisplayUnsupportedRun | undefined =>
  pmStart === undefined || pmEnd === undefined
    ? undefined
    : { type: "range", pmStart, pmEnd };

/**
 * A picture run as the builder names it in a report: by its model range, or
 * by its index among the block's runs where the story has no model positions.
 */
const pictureRunOf = (
  run: { pmStart?: number; pmEnd?: number },
  index: number,
): DisplayUnsupportedRun => runOf(run) ?? { type: "index", index };

const sameRun = (
  left: DisplayUnsupportedRun,
  right: DisplayUnsupportedRun,
): boolean => {
  switch (left.type) {
    case "range":
      return (
        right.type === "range" &&
        left.pmStart === right.pmStart &&
        left.pmEnd === right.pmEnd
      );
    case "index":
      return right.type === "index" && left.index === right.index;
    default:
      left satisfies never;
      return panic(`unhandled run identity: ${JSON.stringify(left)}`);
  }
};

/** The code points in both lists, as many times as both hold each. */
const sharedCodePoints = (
  left: readonly string[],
  right: readonly string[],
): string[] => {
  const unmatched = [...right];
  return left.filter((codePoint) => {
    const at = unmatched.indexOf(codePoint);
    if (at === -1) {
      return false;
    }
    unmatched.splice(at, 1);
    return true;
  });
};

type FieldPlace = {
  readonly block: ParagraphBlock;
  /** The paragraph's measure, or none where the builder would paint none. */
  readonly measure: Measure | undefined;
  readonly runIndex: number;
} & Pick<BlockVisit, "pages" | "pageContexts">;

/**
 * What a field draws, through the builder's own field text: the text the line
 * holding it was measured at, on the page it is painted on. A field whose text
 * depends on the page in a block on several pages expects only what it would
 * draw on every one of them.
 */
const fieldCodePoints = (
  run: FieldRun,
  { block, measure, runIndex, pages, pageContexts }: FieldPlace,
): string[] => {
  const line =
    measure?.kind === "paragraph"
      ? measure.lines.find(({ fieldText }) => fieldText?.has(runIndex))
      : undefined;
  const fields = line === undefined ? undefined : lineFieldText(block, line);
  let shared: string[] | undefined;
  for (const pageIndex of pages) {
    const page =
      pageContexts.get(pageIndex) ??
      panic(`page ${String(pageIndex)} is not in the layout`);
    const drawn = comparableCodePoints(paintedFieldText(run, fields, page));
    shared = shared === undefined ? drawn : sharedCodePoints(shared, drawn);
  }
  return shared ?? [];
};

/** A split table's rows, each with the pages its fragments show it on. */
type RowPages = ReadonlyMap<number, ReadonlySet<number>>;

/**
 * Visits `block` with the measure the builder paints it from: a cell's or text
 * box's blocks pair with their measures by index, as the builder pairs them.
 */
const visitBlock = (
  block: FlowBlock,
  measure: Measure | undefined,
  { pages, story, pageContexts, enclosing, into }: BlockVisit,
  rowPages?: RowPages,
): void => {
  const blockId = String(block.id);
  const scopes = [blockId, ...enclosing];
  const place = { pages, story, scopes };
  switch (block.kind) {
    case "paragraph": {
      for (const [runIndex, run] of block.runs.entries()) {
        if (run.kind === "text") {
          const codePoints = comparableCodePoints(run.text);
          // `w:vanish` text does not print: the model says so, not a report.
          if (run.hidden !== true && codePoints.length > 0) {
            into.push({
              ...place,
              kind: PDF_ITEM_KINDS.text,
              run: runOf(run),
              codePoints,
              item: `text run ${JSON.stringify(snippetOf(run.text))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        // Math paints its plain-text form; one with none paints a stand-in
        // the model does not hold, so there is nothing to expect of it.
        if (run.kind === "math") {
          const codePoints = comparableCodePoints(run.plainText);
          if (codePoints.length > 0) {
            into.push({
              ...place,
              kind: PDF_ITEM_KINDS.text,
              run: runOf(run),
              codePoints,
              item: `math run ${JSON.stringify(snippetOf(run.plainText))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        if (run.kind === "field") {
          const codePoints = fieldCodePoints(run, {
            block,
            measure,
            runIndex,
            pages,
            pageContexts,
          });
          if (codePoints.length > 0) {
            into.push({
              ...place,
              kind: PDF_ITEM_KINDS.text,
              run: runOf(run),
              codePoints,
              item: `field ${JSON.stringify(snippetOf(run.instruction ?? run.fieldType))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        if (run.kind !== "image") {
          continue;
        }
        const placement = isFloatingImageRun(run) ? "floating" : "inline";
        into.push(
          run.preview === undefined
            ? {
                ...place,
                kind: PDF_ITEM_KINDS.picture,
                run: pictureRunOf(run, runIndex),
                src: run.src,
                item: `${placement} picture in block ${blockId}${pmRangeOf(run)}`,
              }
            : {
                ...place,
                kind: PDF_ITEM_KINDS.shape,
                run: pictureRunOf(run, runIndex),
                shape: SHAPE_ITEMS.preview,
                item: `${placement} ${run.preview.kind} preview in block ${blockId}${pmRangeOf(run)}`,
              },
        );
      }
      return;
    }
    case "image": {
      into.push(
        block.preview === undefined
          ? {
              ...place,
              kind: PDF_ITEM_KINDS.picture,
              run: undefined,
              src: block.src,
              item: `picture block ${blockId}${pmRangeOf(block)}`,
            }
          : {
              ...place,
              kind: PDF_ITEM_KINDS.shape,
              run: undefined,
              shape: SHAPE_ITEMS.preview,
              item: `${block.preview.kind} preview block ${blockId}${pmRangeOf(block)}`,
            },
      );
      return;
    }
    case "table": {
      for (const [rowIndex, row] of block.rows.entries()) {
        // A row's content is on the pages that show the row, not on every
        // page the table reaches; a nested table's rows are on its cell's.
        const shownOn = rowPages === undefined ? pages : rowPages.get(rowIndex);
        // A hidden row is not laid out, as a hidden run is not.
        if (row.hidden === true || shownOn === undefined) {
          continue;
        }
        const rowMeasure =
          measure?.kind === "table" ? measure.rows.at(rowIndex) : undefined;
        for (const [cellIndex, cell] of row.cells.entries()) {
          const cellMeasures = rowMeasure?.cells.at(cellIndex)?.blocks;
          for (const [childIndex, child] of cell.blocks.entries()) {
            visitBlock(child, cellMeasures?.at(childIndex), {
              pages: shownOn,
              story,
              pageContexts,
              enclosing: scopes,
              into,
            });
          }
        }
      }
      return;
    }
    case "textBox": {
      if (block.fillColor !== undefined || block.fillGradient !== undefined) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.shape,
          run: undefined,
          shape: SHAPE_ITEMS.textBoxFill,
          item: `text box ${blockId} fill${pmRangeOf(block)}`,
        });
      }
      // As the builder reads the outline: an unnamed dash is solid.
      if (
        block.outlineWidth !== undefined &&
        block.outlineWidth > 0 &&
        presetDashForOutlineAttr(block.outlineStyle) !== "none"
      ) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.shape,
          run: undefined,
          shape: SHAPE_ITEMS.textBoxOutline,
          item: `text box ${blockId} outline${pmRangeOf(block)}`,
        });
      }
      for (const [childIndex, child] of block.content.entries()) {
        visitBlock(
          child,
          measure?.kind === "textBox"
            ? measure.innerMeasures.at(childIndex)
            : undefined,
          { pages, story, pageContexts, enclosing: scopes, into },
        );
      }
      return;
    }
    case "sectionBreak":
    case "pageBreak":
    case "columnBreak":
      return;
    default: {
      const unreachable: never = block;
      panic(`unhandled flow block: ${JSON.stringify(unreachable)}`);
    }
  }
};

/**
 * Whether a block holds anything that paints. Mirrors {@link visitBlock}, but
 * also counts what it may have no item for (a field that draws nothing the
 * audit can expect on every page it is on), so a page of only those is a gap
 * rather than a page with nothing to check.
 */
const holdsContent = (
  block: FlowBlock,
  rows?: ReadonlySet<number>,
): boolean => {
  switch (block.kind) {
    case "paragraph":
      return block.runs.some((run) => {
        switch (run.kind) {
          case "text":
            return (
              run.hidden !== true && comparableCodePoints(run.text).length > 0
            );
          case "math":
            return comparableCodePoints(run.plainText).length > 0;
          case "image":
          case "field":
            return true;
          case "tab":
          case "lineBreak":
          case "renderedPageBreak":
            return false;
          default: {
            const unreachable: never = run;
            return panic(`unhandled run: ${JSON.stringify(unreachable)}`);
          }
        }
      });
    case "image":
      return true;
    case "table":
      return block.rows.some(
        (row, rowIndex) =>
          row.hidden !== true &&
          (rows === undefined || rows.has(rowIndex)) &&
          row.cells.some((cell) =>
            cell.blocks.some((child) => holdsContent(child)),
          ),
      );
    case "textBox":
      return true;
    case "sectionBreak":
    case "pageBreak":
    case "columnBreak":
      return false;
    default: {
      const unreachable: never = block;
      return panic(`unhandled flow block: ${JSON.stringify(unreachable)}`);
    }
  }
};

type PlacedBlock = {
  readonly block: FlowBlock;
  readonly measure: Measure;
  readonly story: DisplayStoryRef;
  readonly pages: Set<number>;
  /** For a table, the rows its fragments show, by row. */
  readonly rowPages: Map<number, Set<number>>;
};

export type LayoutInventory = {
  readonly items: readonly PlacedItem[];
  readonly gaps: readonly AuditGap[];
};

const fragmentRows = ({
  fromRow,
  toRow,
}: {
  readonly fromRow: number;
  readonly toRow: number;
}): Set<number> => {
  const rows = new Set<number>();
  for (let row = fromRow; row < toRow; row += 1) {
    rows.add(row);
  }
  return rows;
};

/**
 * Every item the body's fragments place, once each, and every part of the
 * layout the audit could not enumerate.
 *
 * A paragraph or table split across pages has a fragment on each, so items
 * are collected per block over the union of its fragments rather than per
 * fragment. A paragraph's items carry every page the paragraph appears on; a
 * table row's carry the pages that show that row.
 */
export const layoutInventory = (
  laidOut: Pick<HeadlessLayoutResult, "layout" | "blockLookup" | "furniture">,
): LayoutInventory => {
  const gaps: AuditGap[] = [];
  if (laidOut.layout.pages.length === 0) {
    gaps.push({ kind: AUDIT_GAPS.noPages });
  }
  const blocks = new Map<string, PlacedBlock>();
  const pagesWithContent = new Set<number>();
  for (const [pageIndex, page] of laidOut.layout.pages.entries()) {
    for (const fragment of page.fragments) {
      const blockId = String(fragment.blockId);
      const entry = laidOut.blockLookup.get(blockId);
      if (entry === undefined) {
        gaps.push({ kind: AUDIT_GAPS.missingBlock, pageIndex, blockId });
        continue;
      }
      const rows =
        fragment.kind === "table" ? fragmentRows(fragment) : undefined;
      if (holdsContent(entry.block, rows)) {
        pagesWithContent.add(pageIndex);
      }
      const placed = blocks.get(blockId) ?? {
        block: entry.block,
        measure: entry.measure,
        story:
          entry.noteStory === undefined
            ? BODY_STORY
            : { kind: entry.noteStory.kind, id: entry.noteStory.noteId },
        pages: new Set<number>(),
        rowPages: new Map<number, Set<number>>(),
      };
      placed.pages.add(pageIndex);
      for (const row of rows ?? []) {
        const shownOn = placed.rowPages.get(row) ?? new Set<number>();
        shownOn.add(pageIndex);
        placed.rowPages.set(row, shownOn);
      }
      blocks.set(blockId, placed);
    }
  }
  const totalPages = laidOut.layout.pages.length;
  const sectionPageCounts = buildSectionPageCounts(laidOut.layout.pages);
  const pageContexts = new Map(
    laidOut.layout.pages.map((page, pageIndex) => [
      pageIndex,
      layoutPageFieldContext({
        page,
        totalPages,
        sectionPageCounts,
        runningStyleReferences: laidOut.furniture.runningStyleReferences,
      }),
    ]),
  );
  const items: PlacedItem[] = [];
  for (const { block, measure, story, pages, rowPages } of blocks.values()) {
    visitBlock(
      block,
      measure,
      { pages, story, pageContexts, enclosing: [], into: items },
      block.kind === "table" ? rowPages : undefined,
    );
  }
  const pagesWithItems = new Set(items.flatMap(({ pages }) => [...pages]));
  for (const pageIndex of pagesWithContent) {
    if (!pagesWithItems.has(pageIndex)) {
      gaps.push({ kind: AUDIT_GAPS.unenumeratedContent, pageIndex });
    }
  }
  return { items, gaps };
};

/** A multiset that is consumed as items claim what was drawn. */
class Bag {
  private readonly counts = new Map<string, number>();

  add(key: string): void {
    this.counts.set(key, (this.counts.get(key) ?? 0) + 1);
  }

  take(key: string): boolean {
    const count = this.counts.get(key) ?? 0;
    if (count === 0) {
      return false;
    }
    this.counts.set(key, count - 1);
    return true;
  }
}

/** Primitives no block region claims: page furniture and floating pictures. */
const UNOWNED = "";

type DrawnContent = {
  /** Painted code points, by the block whose region holds them. */
  readonly glyphs: Map<string, Bag>;
  /** Image primitives, by the bytes they paint. */
  readonly pictures: Bag;
  /** How many chart or diagram backdrops were painted. */
  previews: number;
  /** Filled primitives, by the block whose region holds them. */
  readonly fills: Map<string, number>;
  /** Stroked primitives, by the block whose region holds them. */
  readonly strokes: Map<string, number>;
};

const addTo = (counts: Map<string, number>, owner: string): void => {
  counts.set(owner, (counts.get(owner) ?? 0) + 1);
};

/** Takes one from the first scope that has any left. */
const takeFrom = (
  counts: Map<string, number>,
  scopes: readonly string[],
): boolean => {
  const scope = scopes.find((candidate) => (counts.get(candidate) ?? 0) > 0);
  if (scope === undefined) {
    return false;
  }
  counts.set(scope, (counts.get(scope) ?? 0) - 1);
  return true;
};

const sameColor = (left: DisplayColor, right: DisplayColor): boolean =>
  left.r === right.r &&
  left.g === right.g &&
  left.b === right.b &&
  left.a === right.a;

const bytesKey = (bytes: Uint8Array): string =>
  `${String(bytes.length)}:${String(Bun.hash(bytes))}`;

/**
 * Which block owns each of a page's primitives: the innermost region with a
 * block id whose range covers it.
 */
const primitiveOwners = (
  primitiveCount: number,
  regions: readonly DisplayHitRegion[],
): string[] => {
  const owners: string[] = Array.from(
    { length: primitiveCount },
    () => UNOWNED,
  );
  const claim = (region: DisplayHitRegion, inherited: string): void => {
    const owner = region.model?.blockId ?? inherited;
    for (let index = region.from; index < region.to; index += 1) {
      owners[index] = owner;
    }
    for (const child of region.children) {
      claim(child, owner);
    }
  };
  for (const region of regions) {
    claim(region, UNOWNED);
  }
  return owners;
};

const drawnContent = (list: DisplayList): DrawnContent => {
  const drawn: DrawnContent = {
    glyphs: new Map(),
    pictures: new Bag(),
    previews: 0,
    fills: new Map(),
    strokes: new Map(),
  };
  const collect = (primitive: DisplayPrimitive, owner: string): void => {
    switch (primitive.kind) {
      case "glyphRun": {
        const bag = drawn.glyphs.get(owner) ?? new Bag();
        for (const codePoint of comparableCodePoints(primitive.text)) {
          bag.add(codePoint);
        }
        drawn.glyphs.set(owner, bag);
        return;
      }
      case "image": {
        const source = list.images[primitive.image];
        if (source !== undefined) {
          drawn.pictures.add(bytesKey(source.bytes));
        }
        return;
      }
      case "rect":
        if (primitive.fill !== undefined) {
          if (sameColor(primitive.fill, PREVIEW_BACKGROUND)) {
            drawn.previews += 1;
          }
          addTo(drawn.fills, owner);
        }
        if (primitive.stroke !== undefined) {
          addTo(drawn.strokes, owner);
        }
        return;
      case "polygon":
        addTo(drawn.fills, owner);
        return;
      case "line":
      case "polyline":
        addTo(drawn.strokes, owner);
        return;
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        for (const child of primitive.children) {
          collect(child, owner);
        }
        return;
      default: {
        const unreachable: never = primitive;
        panic(`unhandled display primitive: ${JSON.stringify(unreachable)}`);
      }
    }
  };
  for (const page of list.pages) {
    const owners = primitiveOwners(page.primitives.length, page.regions);
    for (const [index, primitive] of page.primitives.entries()) {
      collect(primitive, owners[index] ?? UNOWNED);
    }
  }
  return drawn;
};

const sameStory = (left: DisplayStoryRef, right: DisplayStoryRef): boolean => {
  switch (left.kind) {
    case "body":
      return right.kind === "body";
    case "header":
    case "footer":
      return right.kind === left.kind && right.rId === left.rId;
    case "footnote":
    case "endnote":
      return right.kind === left.kind && right.id === left.id;
    default: {
      const unreachable: never = left;
      return panic(`unhandled story: ${JSON.stringify(unreachable)}`);
    }
  }
};

const isBlockConstruct = (construct: string): boolean =>
  BLOCK_CONSTRUCTS.some((candidate) => candidate === construct);

const isItemConstruct = (placed: PlacedItem, construct: string): boolean => {
  const constructs =
    placed.kind === PDF_ITEM_KINDS.shape
      ? ITEM_CONSTRUCTS[placed.shape]
      : ITEM_CONSTRUCTS[placed.kind];
  return constructs.some((candidate) => candidate === construct);
};

/** Whether a report names this item, by story, block and run. */
const namesItem = (
  { construct, pageIndex, item }: DisplayUnsupported,
  placed: PlacedItem,
): boolean => {
  if (
    item === undefined ||
    !placed.pages.has(pageIndex) ||
    !sameStory(item.story, placed.story)
  ) {
    return false;
  }
  if (isBlockConstruct(construct)) {
    return placed.scopes.includes(item.blockId);
  }
  if (!isItemConstruct(placed, construct)) {
    return false;
  }
  if (item.blockId !== placed.scopes.at(0)) {
    return false;
  }
  return item.run === undefined || placed.run === undefined
    ? item.run === placed.run
    : sameRun(item.run, placed.run);
};

type ClaimReport = (placed: PlacedItem) => boolean;

/**
 * Accounts for a missing item with a report that names it. A report about one
 * item is spent on it; a report that a block was not painted covers all of it.
 */
const reportClaims = (
  unsupported: readonly DisplayUnsupported[],
): ClaimReport => {
  const spent = new Set<number>();
  return (placed) => {
    const index = unsupported.findIndex(
      (report, candidate) => !spent.has(candidate) && namesItem(report, placed),
    );
    const report = unsupported[index];
    if (report === undefined) {
      return false;
    }
    if (!isBlockConstruct(report.construct)) {
      spent.add(index);
    }
    return true;
  };
};

const firstPage = (pages: ReadonlySet<number>): number => Math.min(...pages);

/** Whether the item is drawn, consuming what it was matched against. */
const claimDrawn = (
  placed: PlacedItem,
  drawn: DrawnContent,
  keyOfSource: (src: string) => string | undefined,
): boolean => {
  switch (placed.kind) {
    case PDF_ITEM_KINDS.text: {
      let complete = true;
      for (const codePoint of placed.codePoints) {
        const found = placed.scopes.some(
          (scope) => drawn.glyphs.get(scope)?.take(codePoint) === true,
        );
        complete &&= found;
      }
      return complete;
    }
    case PDF_ITEM_KINDS.picture: {
      const key = keyOfSource(placed.src);
      return key !== undefined && drawn.pictures.take(key);
    }
    case PDF_ITEM_KINDS.shape:
      switch (placed.shape) {
        case SHAPE_ITEMS.preview:
          if (drawn.previews === 0) {
            return false;
          }
          drawn.previews -= 1;
          return true;
        case SHAPE_ITEMS.textBoxFill:
          return takeFrom(drawn.fills, placed.scopes);
        case SHAPE_ITEMS.textBoxOutline:
          return takeFrom(drawn.strokes, placed.scopes);
        default: {
          const unreachable: never = placed.shape;
          return panic(`unhandled shape item: ${String(unreachable)}`);
        }
      }
    default: {
      const unreachable: never = placed;
      return panic(`unhandled placed item: ${JSON.stringify(unreachable)}`);
    }
  }
};

/**
 * The first hop: every placed item has primitives in the display list, or the
 * display list reports a construct that can drop it, naming it.
 */
export const displayListDrops = (
  items: readonly PlacedItem[],
  list: DisplayList,
): SilentDrop[] => {
  const drawn = drawnContent(list);
  const reported = reportClaims(list.unsupported);
  // Interned the way the builder interns them, so a picture is matched by the
  // bytes the display list holds rather than by how its URL happens to spell
  // them. A source that does not intern is one the builder reports.
  const images = new ImageTable();
  const keyOfSource = (src: string): string | undefined => {
    const ref = images.intern(src);
    const source = ref === undefined ? undefined : images.snapshot()[ref];
    return source === undefined ? undefined : bytesKey(source.bytes);
  };
  const drops: SilentDrop[] = [];
  for (const placed of items) {
    if (claimDrawn(placed, drawn, keyOfSource) || reported(placed)) {
      continue;
    }
    drops.push({
      pageIndex: firstPage(placed.pages),
      kind: placed.kind,
      layer: PDF_AUDIT_LAYERS.displayList,
      item: placed.item,
    });
  }
  return drops;
};

/**
 * What a page's content stream is counted by. Fills and strokes are kept
 * apart because a fill is exactly one `f`, while a stroke may be several
 * paths (dashes drawn edge by edge, a double line), so only the fill count is
 * tight; both are lower bounds.
 */
const PAINT_COUNTS = [
  { count: "picture", kind: PDF_ITEM_KINDS.picture, label: "image" },
  { count: "text", kind: PDF_ITEM_KINDS.text, label: "text run" },
  { count: "fill", kind: PDF_ITEM_KINDS.shape, label: "filled shape" },
  { count: "stroke", kind: PDF_ITEM_KINDS.shape, label: "stroked shape" },
] as const satisfies readonly {
  readonly count: string;
  readonly kind: PdfItemKind;
  readonly label: string;
}[];

type PageExpectation = Record<(typeof PAINT_COUNTS)[number]["count"], number>;

/**
 * The strokes a rectangle's outline paints, by pattern. A solid outline is
 * one path; a dashed or dotted one is four edges, each stroked whatever its
 * length; a double or wavy edge is skipped when degenerate, so those promise
 * nothing countable.
 */
const RECT_OUTLINE_STROKES = {
  solid: 1,
  dashed: 4,
  dotted: 4,
  double: 0,
  wavy: 0,
} as const satisfies Record<DisplayStrokePattern, number>;

/** What one page's primitives oblige its content stream to show, at least. */
const pageExpectation = (
  primitives: readonly DisplayPrimitive[],
  undrawableImages: ReadonlySet<number>,
): PageExpectation => {
  const expected: PageExpectation = { picture: 0, text: 0, fill: 0, stroke: 0 };
  const visit = (primitive: DisplayPrimitive): void => {
    switch (primitive.kind) {
      case "glyphRun":
        if (primitive.text.length > 0 && primitive.fontSizePx > 0) {
          expected.text += 1;
        }
        return;
      case "image": {
        const keepsNothing =
          primitive.crop !== undefined &&
          (primitive.crop.l + primitive.crop.r >= 1 ||
            primitive.crop.t + primitive.crop.b >= 1);
        if (!keepsNothing && !undrawableImages.has(primitive.image)) {
          expected.picture += 1;
        }
        return;
      }
      case "rect":
        if (primitive.fill !== undefined) expected.fill += 1;
        if (primitive.stroke !== undefined) {
          expected.stroke += RECT_OUTLINE_STROKES[primitive.stroke.pattern];
        }
        return;
      case "line":
        if (
          primitive.hatch === undefined &&
          (primitive.x1Px !== primitive.x2Px ||
            primitive.y1Px !== primitive.y2Px)
        ) {
          expected.stroke += 1;
        }
        return;
      case "polygon":
        if (primitive.points.length > 0) expected.fill += 1;
        return;
      case "polyline":
        if (primitive.points.length > 1) expected.stroke += 1;
        return;
      case "clipGroup":
      case "rotateGroup":
      case "opacityGroup":
        for (const child of primitive.children) {
          visit(child);
        }
        return;
      default: {
        const unreachable: never = primitive;
        panic(`unhandled display primitive: ${JSON.stringify(unreachable)}`);
      }
    }
  };
  for (const primitive of primitives) {
    visit(primitive);
  }
  return expected;
};

const IMAGE_DRAW = /\/Im\d+ Do$/gmu;
/** The painter opens one text object per glyph run. */
const TEXT_OBJECT = /^BT$(.*?)^ET$/gmsu;
/** A `Tj` string or a `TJ` array with something in it. */
const SHOWS_TEXT = /^(?:\(.+\) Tj|\[.+\] TJ)$/mu;
const FILL_PAINT = /^f\*?$/gmu;
const STROKE_PAINT = /^S$/gmu;

const countOf = (pattern: RegExp, text: string): number =>
  text.match(pattern)?.length ?? 0;

/**
 * Text objects that show text, each counted once however many operators the
 * painter split its run into: an object left with no `Tj` or `TJ` paints
 * nothing.
 */
const textObjectsShowingText = (stream: string): number =>
  [...stream.matchAll(TEXT_OBJECT)].filter(([, body = ""]) =>
    SHOWS_TEXT.test(body),
  ).length;

const OBJECT_HEADER = /(\d+) 0 obj\n/uy;
const STREAM_LENGTH = /\/Length (\d+)>>$/u;
const STREAM_START = "stream\n";
const STREAM_END = "\nendstream\nendobj\n";
const OBJECT_END = "\nendobj\n";
const STREAM_FILTER = /\/Filter\s*(\[[^\]]*\]|\/[^\s/[\]<>()]+)/gu;
const FLATE_DECODE = "/FlateDecode";
const PAGES_KIDS = /\/Type \/Pages\b[^\n]*?\/Kids \[([^\]]*)\]/u;
const CONTENTS_REF = /\/Contents (\d+) 0 R/u;
const REF = /(\d+) 0 R/gu;

type PdfObject =
  | { readonly kind: "value"; readonly text: string }
  | {
      readonly kind: "stream";
      readonly dict: string;
      readonly data: Uint8Array;
    };

/**
 * The objects of a PDF folio's writer produced, by number.
 *
 * Read sequentially from the first object, skipping each stream's bytes by its
 * stated length, so binary stream data can never be mistaken for structure.
 */
const pdfObjects = (bytes: Uint8Array): Map<number, PdfObject> => {
  const text = Buffer.from(bytes).toString("latin1");
  const objects = new Map<number, PdfObject>();
  let cursor = text.indexOf("1 0 obj\n");
  while (cursor >= 0) {
    OBJECT_HEADER.lastIndex = cursor;
    const header = OBJECT_HEADER.exec(text);
    if (header === null) {
      break;
    }
    const id = Number(header[1]);
    const bodyStart = cursor + header[0].length;
    const lineEnd = text.indexOf("\n", bodyStart);
    const firstLine = text.slice(bodyStart, lineEnd);
    const length = STREAM_LENGTH.exec(firstLine);
    if (length !== null && text.startsWith(STREAM_START, lineEnd + 1)) {
      const dataStart = lineEnd + 1 + STREAM_START.length;
      const dataEnd = dataStart + Number(length[1]);
      objects.set(id, {
        kind: "stream",
        dict: firstLine,
        data: bytes.subarray(dataStart, dataEnd),
      });
      cursor = text.startsWith(STREAM_END, dataEnd)
        ? dataEnd + STREAM_END.length
        : -1;
      continue;
    }
    const end = text.indexOf(OBJECT_END, bodyStart);
    if (end < 0) {
      break;
    }
    objects.set(id, { kind: "value", text: text.slice(bodyStart, end) });
    cursor = end + OBJECT_END.length;
  }
  return objects;
};

class PdfStructureError extends TaggedError("PdfStructureError")<{
  message: string;
  cause?: unknown;
}> {}

/**
 * A content stream's bytes as the page reads them. The writer compresses with
 * `/FlateDecode` alone; a stream with any other filter, or several, is not
 * one this audit can count paint in, and reading it raw would count nothing.
 */
const decodedStream = (
  { dict, data }: { readonly dict: string; readonly data: Uint8Array },
  pageId: string,
): Result<string, PdfStructureError> => {
  const filters = [...dict.matchAll(STREAM_FILTER)].map(([, filter]) => filter);
  const filter = filters.at(0);
  if (filters.length === 0) {
    return Result.ok(Buffer.from(data).toString("latin1"));
  }
  if (filters.length > 1 || filter !== FLATE_DECODE) {
    return Result.err(
      new PdfStructureError({
        message: `page object ${pageId} has a content stream filtered by ${filters.join(" ")}`,
      }),
    );
  }
  return Result.try({
    try: () => Buffer.from(inflateSync(data)).toString("latin1"),
    catch: (cause: unknown) =>
      new PdfStructureError({
        message: `page object ${pageId} has a content stream that does not inflate`,
        cause,
      }),
  });
};

/** Each page's content stream, decompressed, in page order. */
export const pageContentStreams = (
  bytes: Uint8Array,
): Result<string[], PdfStructureError> => {
  const objects = pdfObjects(bytes);
  const pages = [...objects.values()].flatMap((object) => {
    if (object.kind !== "value") return [];
    const kids = PAGES_KIDS.exec(object.text);
    return kids === null ? [] : [kids[1] ?? ""];
  });
  const kids = pages.at(0);
  if (pages.length !== 1 || kids === undefined) {
    return Result.err(
      new PdfStructureError({
        message: `the exported PDF has ${String(pages.length)} page trees, not one`,
      }),
    );
  }
  const streams: string[] = [];
  for (const [, pageId] of kids.matchAll(REF)) {
    const page = objects.get(Number(pageId));
    const contents =
      page?.kind === "value" ? CONTENTS_REF.exec(page.text) : null;
    const stream =
      contents === null ? undefined : objects.get(Number(contents[1]));
    if (stream?.kind !== "stream") {
      return Result.err(
        new PdfStructureError({
          message: `page object ${String(pageId)} has no content stream`,
        }),
      );
    }
    const decoded = decodedStream(stream, pageId ?? "");
    if (decoded.isErr()) return Result.err(decoded.error);
    streams.push(decoded.value);
  }
  return Result.ok(streams);
};

const UNDRAWABLE_IMAGE_DETAIL = /^image (\d+): /u;

/**
 * The second hop: every page's content stream shows at least as many images,
 * text runs and painted paths as its primitives ask for, apart from the images
 * the writer reported it could not carry. What a drawn picture leaves out of
 * itself is reported under another construct and excuses no draw.
 */
export const pdfDrops = (
  list: DisplayList,
  written: {
    readonly bytes: Uint8Array;
    readonly unsupported: readonly DisplayUnsupported[];
  },
): Result<SilentDrop[], PdfStructureError> => {
  const streams = pageContentStreams(written.bytes);
  if (streams.isErr()) return Result.err(streams.error);
  if (streams.value.length !== list.pages.length) {
    return Result.err(
      new PdfStructureError({
        message: `the exported PDF has ${String(streams.value.length)} pages for ${String(list.pages.length)} display pages`,
      }),
    );
  }
  const undrawable = new Map<number, Set<number>>();
  for (const { construct, pageIndex, detail } of written.unsupported) {
    const image = UNDRAWABLE_IMAGE_DETAIL.exec(detail);
    if (construct !== UNSUPPORTED_CONSTRUCT.imageFormat || image === null) {
      continue;
    }
    const pageImages = undrawable.get(pageIndex) ?? new Set<number>();
    pageImages.add(Number(image[1]));
    undrawable.set(pageIndex, pageImages);
  }
  const drops: SilentDrop[] = [];
  for (const [pageIndex, page] of list.pages.entries()) {
    const stream =
      streams.value[pageIndex] ??
      panic(`page ${String(pageIndex)} lost its content stream`);
    const expected = pageExpectation(
      page.primitives,
      undrawable.get(pageIndex) ?? new Set(),
    );
    const shown: PageExpectation = {
      picture: countOf(IMAGE_DRAW, stream),
      text: textObjectsShowingText(stream),
      fill: countOf(FILL_PAINT, stream),
      stroke: countOf(STROKE_PAINT, stream),
    };
    for (const { count, kind, label } of PAINT_COUNTS) {
      const missing = expected[count] - shown[count];
      if (missing > 0) {
        drops.push({
          pageIndex,
          kind,
          layer: PDF_AUDIT_LAYERS.pdf,
          item: `${String(missing)} of ${String(expected[count])} ${label} primitives on the page are not painted`,
        });
      }
    }
  }
  return Result.ok(drops);
};

class PdfExportFailedError extends TaggedError("PdfExportFailedError")<{
  message: string;
}> {}

/**
 * The clock `exportDocxToPdf` reads fields with for a `timestamp` of
 * {@link FIXED_TIMESTAMP} and no zone or locale.
 */
const AUDIT_CLOCK = {
  instant: new Date(FIXED_TIMESTAMP),
  timeZone: DEFAULT_FIELD_TIME_ZONE,
  locale: DEFAULT_FIELD_LOCALE,
};

/** What an export produced, kept so both hops can be audited against it. */
export type AuditableExport = {
  readonly laidOut: HeadlessLayoutResult;
  readonly list: DisplayList;
  readonly written: WriteDisplayListPdfResult;
};

/**
 * Export one package as `exportDocxToPdf` does, keeping the layout and the
 * display list the export discards.
 *
 * Composed from `layoutHeadlessDisplayList` and `writeDisplayListPdf`, the two
 * halves the export itself composes, so what is audited is what it writes.
 */
export const exportForAudit = async (
  input: ArrayBuffer,
  timings: StageTimings = {},
): Promise<Result<AuditableExport, PdfExportFailedError>> => {
  const callerProvider = getMeasureProvider();
  installHeadlessMeasureProvider(NO_FONTS);
  try {
    const built = await timeStage(timings, "layout", () =>
      // As `exportDocxToPdf`, which builds its list for print.
      layoutHeadlessDisplayList(input, {
        cellTextMode: "print",
        clock: AUDIT_CLOCK,
      }),
    );
    if (built.isErr()) {
      return Result.err(
        new PdfExportFailedError({ message: describeError(built.error) }),
      );
    }
    const { laidOut, list } = built.value;
    const written = await timeStage(timings, "write", () =>
      writeDisplayListPdf(list, {
        fonts: NO_FONTS,
        timestamp: FIXED_TIMESTAMP,
      }),
    );
    if (written.isErr()) {
      return Result.err(
        new PdfExportFailedError({ message: describeError(written.error) }),
      );
    }
    return Result.ok({ laidOut, list, written: written.value });
  } finally {
    setMeasureProvider(callerProvider);
  }
};

export type AuditFindings = {
  /** Both hops' silent drops, in page order within each hop. */
  readonly drops: readonly SilentDrop[];
  readonly gaps: readonly AuditGap[];
};

export const auditFindings = ({
  laidOut,
  list,
  written,
}: AuditableExport): Result<AuditFindings, PdfStructureError> => {
  const { items, gaps } = layoutInventory(laidOut);
  return pdfDrops(list, written).map((painted) => ({
    drops: displayListDrops(items, list).concat(painted),
    gaps,
  }));
};

export type PdfExportAudit =
  | { readonly status: "export-failed"; readonly reason: string }
  | ({
      readonly status: "audited";
      readonly pageCount: number;
    } & AuditFindings);

export const auditPdfExport = async (
  input: ArrayBuffer,
  timings: StageTimings = {},
): Promise<PdfExportAudit> => {
  const exported = await exportForAudit(input, timings);
  if (exported.isErr()) {
    return { status: "export-failed", reason: exported.error.message };
  }
  const findings = await timeStage(timings, "audit", () =>
    auditFindings(exported.value),
  );
  if (findings.isErr()) {
    return { status: "export-failed", reason: findings.error.message };
  }
  return {
    status: "audited",
    pageCount: exported.value.list.pages.length,
    ...findings.value,
  };
};

export const runPdfExportInvariant = async ({
  buffer,
}: CorpusInvariantInput): Promise<CorpusEvaluatedOutcome> => {
  const timings: StageTimings = {};
  const audited = await Result.tryPromise({
    try: () => auditPdfExport(buffer, timings),
    catch: (cause: unknown) => cause,
  });
  if (audited.isErr()) {
    return {
      status: "evaluated",
      failures: [
        failureFromAssertion(
          EXTENDED_CORPUS_INVARIANTS.pdfExport,
          `export threw: ${describeError(audited.error)}`,
        ),
      ],
      timings,
    };
  }
  const audit = audited.value;
  if (audit.status === "export-failed") {
    return {
      status: "evaluated",
      failures: [
        failureFromAssertion(
          EXTENDED_CORPUS_INVARIANTS.pdfExport,
          `export failed: ${audit.reason}`,
        ),
      ],
      timings,
    };
  }
  // One failure per kind and hop, and per gap kind: the census groups by
  // message, and the item itself is in the scoped run's artifact.
  const messages = new Set([
    ...audit.gaps.map(({ kind }) => `the audit could not enumerate: ${kind}`),
    ...audit.drops.map(
      ({ kind, layer }) =>
        `${kind} missing from the ${layer} with no reported failure`,
    ),
  ]);
  const failures = [...messages].map((message) =>
    failureFromAssertion(EXTENDED_CORPUS_INVARIANTS.pdfExport, message),
  );
  return { status: "evaluated", failures, timings };
};
