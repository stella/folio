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
 *   primitive in its own or an enclosing block's region on one of its pages,
 *   each chart or diagram preview paints its backdrop and each straight line
 *   its stroke in its own block's region on one of its pages, and a text box's fill and its outline each
 *   paint a primitive of their own in its region;
 * - display list to PDF: each page's content stream shows at least as many
 *   images, text runs and filled or stroked paths as the page's primitives
 *   ask for.
 *
 * An item missing from the display list counts as reported only when the
 * builder reported a construct that can drop that kind of item, on one of its
 * pages, naming that item: the same story and block, and the same run or the
 * same part of a text box when the report names one. A report about one
 * picture or one text box paint excuses one missing item; a report that a
 * whole block was not painted (no measure, a measure of another kind, a
 * fragment kind with no builder) excuses what that block holds. A report that names no item, such as one about page furniture,
 * excuses nothing in the body. An image missing from the PDF counts as
 * reported only when the writer reported that image.
 *
 * A layout the audit cannot enumerate fails rather than passing empty: no
 * pages, a fragment whose block the lookup lacks, a story on a page that holds
 * content the audit has no item kind for, or a story of which a report excuses
 * every item, so that nothing in it was checked.
 *
 * Headers, footers and footnotes reach the builder as furniture rather than as
 * fragments. A header or footer is painted whole on every page that shows it;
 * a footnote continued across pages shows each page the slice of it that the
 * page's window holds. Their items are expected once per such page, inside
 * that page's story: the header and footer the builder's own rule selects for
 * the page, and each footnote's slice the page carries.
 */

import { panic, Result, TaggedError } from "better-result";
import { inflateSync } from "node:zlib";

import { selectForPage } from "@stll/folio-core/display-list/build/furniture";
import { PREVIEW_BACKGROUND } from "@stll/folio-core/display-list/build/previewPrimitives";
import { asMeasured } from "@stll/folio-core/display-list/build/storyPrimitives";
import { resolveOutlineStroke } from "@stll/folio-core/display-list/build/strokes";
import type {
  DisplayColor,
  DisplayHitRegion,
  DisplayList,
  DisplayPrimitive,
  DisplayStoryRef,
  DisplayStrokePattern,
  DisplayUnsupported,
  DisplayUnsupportedItemPart,
  DisplayUnsupportedRun,
} from "@stll/folio-core/display-list/types";
import {
  UNSUPPORTED_CONSTRUCT,
  UNSUPPORTED_ITEM_PARTS,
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
  type LineFieldText,
  lineFieldText,
  type PageFieldContext,
  paintedFieldText,
} from "@stll/folio-core/fields/paintedFieldText";
import { buildSectionPageCounts } from "@stll/folio-core/fields/sectionPageCounts";
import { installHeadlessMeasureProvider } from "@stll/folio-core/fonts/headlessMeasure";
import {
  type HeadlessDisplayList,
  layoutHeadlessDisplayList,
} from "@stll/folio-core/headless-display-list";
import {
  HEADLESS_LAYOUT_GAPS,
  type HeadlessLayoutResult,
} from "@stll/folio-core/headless-layout";
import {
  footnoteBlockExtents,
  footnoteWindowShows,
} from "@stll/folio-core/layout-engine/footnoteContinuation";
import { joinFieldPiece } from "@stll/folio-core/layout-engine/measure/fieldResultText";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "@stll/folio-core/layout-engine/measure/measureProvider";
import { toPaintedText } from "@stll/folio-core/layout-engine/measure/textMeasurementPolicy";
import {
  type FieldRun,
  type FlowBlock,
  type FootnoteContent,
  type FootnoteWindow,
  type HeaderFooterContent,
  type ImageRun,
  isFloatingImageRun,
  type Measure,
  type MeasuredFieldText,
  type MeasuredLine,
  type ParagraphBlock,
  type Run,
  type TextBoxBlock,
} from "@stll/folio-core/layout-engine/types";
import { sliceRunsForLine } from "@stll/folio-core/layout-painter/renderParagraph";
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
  excusedStory: "excused-story",
  unplacedField: "unplaced-field",
} as const;

export type AuditGap =
  | { readonly kind: typeof AUDIT_GAPS.noPages }
  | {
      /** The layout found no page for a field, so the audit cannot say which it paints. */
      readonly kind: typeof AUDIT_GAPS.unplacedField;
      readonly pmStart: number;
      readonly detail: string;
    }
  | {
      readonly kind: typeof AUDIT_GAPS.missingBlock;
      readonly pageIndex: number;
      readonly blockId: string;
    }
  | {
      readonly kind:
        typeof AUDIT_GAPS.unenumeratedContent | typeof AUDIT_GAPS.excusedStory;
      readonly pageIndex: number;
      readonly story: DisplayStoryRef;
    };

export const describeAuditGap = (gap: AuditGap): string => {
  switch (gap.kind) {
    case AUDIT_GAPS.noPages:
      return "the layout has no pages";
    case AUDIT_GAPS.unplacedField:
      return `the field at ${String(gap.pmStart)} has no page: ${gap.detail}`;
    case AUDIT_GAPS.missingBlock:
      return `page ${String(gap.pageIndex + 1)} places block ${gap.blockId}, which the block lookup lacks`;
    case AUDIT_GAPS.unenumeratedContent:
      return `page ${String(gap.pageIndex + 1)}: ${storyKey(gap.story)} holds content the audit has no item for`;
    case AUDIT_GAPS.excusedStory:
      return `page ${String(gap.pageIndex + 1)}: a report excuses every item of ${storyKey(gap.story)}, so none of it was checked`;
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

/**
 * What a report of each construct means for the items it names: that the
 * builder could not paint a whole block (a layout or builder integrity
 * failure), that one item is a known gap the export reports by design, or
 * nothing the audit excuses an item by. Total over the constructs, so a new
 * one cannot land unclassified.
 */
const REPORT_CLASSES = {
  integrity: "integrity",
  knownGap: "known-gap",
  unmatched: "unmatched",
} as const;

type ReportClass = (typeof REPORT_CLASSES)[keyof typeof REPORT_CLASSES];

const CONSTRUCT_CLASSES = {
  [UNSUPPORTED_CONSTRUCT.textEffect]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.horizontalScale]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.emphasisMark]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.textShadowEffect]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.hiddenRun]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.mathRun]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.imageFormat]: REPORT_CLASSES.knownGap,
  [UNSUPPORTED_CONSTRUCT.pictureOmission]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.imageSource]: REPORT_CLASSES.knownGap,
  [UNSUPPORTED_CONSTRUCT.unresolvedColor]: REPORT_CLASSES.knownGap,
  [UNSUPPORTED_CONSTRUCT.bidiReordering]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.verticalCellText]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.pageBorders]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.watermark]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.footnoteContent]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.headerFooterContent]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.textBoxVerticalAlign]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.textBoxGradientFill]: REPORT_CLASSES.knownGap,
  [UNSUPPORTED_CONSTRUCT.textBoxRoundedCorners]: REPORT_CLASSES.unmatched,
  [UNSUPPORTED_CONSTRUCT.fragmentKind]: REPORT_CLASSES.integrity,
  [UNSUPPORTED_CONSTRUCT.missingBlock]: REPORT_CLASSES.integrity,
  [UNSUPPORTED_CONSTRUCT.measureMismatch]: REPORT_CLASSES.integrity,
} as const satisfies Record<UnsupportedConstruct, ReportClass>;

/** The constructs of one class. */
type ConstructOf<Class extends ReportClass> = {
  [
    Construct in keyof typeof CONSTRUCT_CLASSES
  ]: (typeof CONSTRUCT_CLASSES)[Construct] extends Class ? Construct : never;
}[keyof typeof CONSTRUCT_CLASSES];

/**
 * The shapes the audit expects. A text box's fill and outline are separate
 * paints, so each is its own item, named apart by the builder's reports: a
 * fill that survives cannot stand in for an outline that did not.
 */
const SHAPE_ITEMS = {
  preview: "preview",
  straightLine: "straightLine",
  ...UNSUPPORTED_ITEM_PARTS,
} as const;

type ShapeItem = (typeof SHAPE_ITEMS)[keyof typeof SHAPE_ITEMS];

/**
 * The constructs whose report about an item can account for it missing: only
 * known gaps, by type.
 */
const ITEM_CONSTRUCTS = {
  [PDF_ITEM_KINDS.picture]: [
    UNSUPPORTED_CONSTRUCT.imageFormat,
    UNSUPPORTED_CONSTRUCT.imageSource,
  ],
  [PDF_ITEM_KINDS.text]: [],
  [SHAPE_ITEMS.preview]: [],
  [SHAPE_ITEMS.straightLine]: [],
  [SHAPE_ITEMS.textBoxFill]: [
    UNSUPPORTED_CONSTRUCT.textBoxGradientFill,
    UNSUPPORTED_CONSTRUCT.unresolvedColor,
  ],
  [SHAPE_ITEMS.textBoxOutline]: [UNSUPPORTED_CONSTRUCT.unresolvedColor],
} as const satisfies Record<
  Exclude<PdfItemKind, typeof PDF_ITEM_KINDS.shape> | ShapeItem,
  readonly ConstructOf<typeof REPORT_CLASSES.knownGap>[]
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
  /** The namespace its paint is owned under: see {@link ownerOf}. */
  readonly owner: string;
  /** Its own block first, then every enclosing block, innermost first. */
  readonly scopes: readonly [string, ...string[]];
  /** The run it is, for an item that is one run of a paragraph. */
  readonly run: DisplayUnsupportedRun | undefined;
  readonly item: string;
};

type PlacedShape =
  | { readonly shape: Exclude<ShapeItem, typeof SHAPE_ITEMS.straightLine> }
  | {
      readonly shape: typeof SHAPE_ITEMS.straightLine;
      /** What its stroke measures, by {@link lineMeasure}. */
      readonly measure: string;
    };

/** One item the layout placed, with the pages and blocks it belongs to. */
type PlacedItem = ItemPlace &
  (
    | {
        readonly kind: typeof PDF_ITEM_KINDS.text;
        readonly codePoints: readonly string[];
      }
    | { readonly kind: typeof PDF_ITEM_KINDS.picture; readonly src: string }
    | ({ readonly kind: typeof PDF_ITEM_KINDS.shape } & PlacedShape)
  );

/**
 * What the builder paints a field with: each page's field context, by page
 * index, and each field run's text as the line holding it was measured.
 */
type FieldReads = {
  readonly pages: ReadonlyMap<number, PageFieldContext>;
  readonly texts: LineFieldText;
};

type BlockVisit = {
  readonly pages: ReadonlySet<number>;
  readonly story: DisplayStoryRef;
  readonly fields: FieldReads;
  /** The namespace its paint is owned under: see {@link ownerOf}. */
  readonly owner: string;
  /** Names the story in an item's description; empty in the body flow. */
  readonly label: string;
  /** Enclosing blocks, innermost first. */
  readonly enclosing: readonly string[];
  readonly into: PlacedItem[];
};

/** The block an item is, under the namespace its paint is owned in. */
const ownKey = ({ owner, scopes: [blockId] }: ItemPlace): string =>
  owner + blockId;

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

type FieldSource = Pick<BlockVisit, "fields">;

/** What a field draws on one page, through the builder's own field text. */
const fieldCodePointsOn = (
  run: FieldRun,
  { fields }: FieldSource,
  pageIndex: number,
): string[] =>
  comparableCodePoints(
    paintedFieldText(
      run,
      fields.texts,
      fields.pages.get(pageIndex) ??
        panic(`page ${String(pageIndex)} is not in the layout`),
    ),
  );

/**
 * What a field draws on every page it is on. A field whose text depends on
 * the page (`PAGE`) in a block on several pages expects only what it would
 * draw on every one of them.
 */
const fieldCodePoints = (
  run: FieldRun,
  { pages, ...place }: FieldSource & Pick<BlockVisit, "pages">,
): string[] => {
  let shared: string[] | undefined;
  for (const pageIndex of pages) {
    const drawn = fieldCodePointsOn(run, place, pageIndex);
    shared = shared === undefined ? drawn : sharedCodePoints(shared, drawn);
  }
  return shared ?? [];
};

/** A split table's rows, each with the pages its fragments show it on. */
type RowPages = ReadonlyMap<number, ReadonlySet<number>>;

/** A paragraph's run, with its index among the paragraph's runs. */
type IndexedRun = readonly [number, Run];

const SHOWN = { whole: "whole", rows: "rows", runs: "runs" } as const;

/**
 * What of a block the visited pages show: all of it, the rows of a split
 * table, or the runs of the lines a footnote's window shows.
 */
type Shown =
  | { readonly kind: typeof SHOWN.whole }
  | { readonly kind: typeof SHOWN.rows; readonly rowPages: RowPages }
  | { readonly kind: typeof SHOWN.runs; readonly runs: readonly IndexedRun[] };

const WHOLE: Shown = { kind: SHOWN.whole };

const runsShown = (
  block: ParagraphBlock,
  shown: Shown,
): readonly IndexedRun[] => {
  switch (shown.kind) {
    case SHOWN.whole:
      return [...block.runs.entries()];
    case SHOWN.runs:
      return shown.runs;
    case SHOWN.rows:
      return panic(`paragraph ${String(block.id)} is shown by table rows`);
    default:
      shown satisfies never;
      return panic(`unhandled shown part: ${JSON.stringify(shown)}`);
  }
};

/** The pages a table row is on: a nested table's rows are on its cell's. */
const rowShownOn = (
  shown: Shown,
  rowIndex: number,
  pages: ReadonlySet<number>,
): ReadonlySet<number> | undefined => {
  switch (shown.kind) {
    case SHOWN.whole:
      return pages;
    case SHOWN.rows:
      return shown.rowPages.get(rowIndex);
    case SHOWN.runs:
      return panic("a table is shown by paragraph runs");
    default:
      shown satisfies never;
      return panic(`unhandled shown part: ${JSON.stringify(shown)}`);
  }
};

type DrawnPreview = NonNullable<ImageRun["preview"]>;

type LineMeasure = {
  readonly widthPx: number;
  readonly heightPx: number;
  readonly thicknessPx: number;
};

/** Tells a drawn line from an underline or a border beside it. */
const lineMeasure = ({ widthPx, heightPx, thicknessPx }: LineMeasure): string =>
  [widthPx, heightPx, thicknessPx].map((px) => px.toFixed(1)).join("x");

/** What a drawing without a picture paints; a line with no stroke, nothing. */
const previewShape = ({
  preview,
  width,
  height,
}: {
  readonly preview: DrawnPreview;
  readonly width: number;
  readonly height: number;
}): PlacedShape | undefined => {
  if (preview.kind !== "line") return { shape: SHAPE_ITEMS.preview };
  const stroke = preview.stroke && resolveOutlineStroke(preview.stroke).stroke;
  return stroke === undefined
    ? undefined
    : {
        shape: SHAPE_ITEMS.straightLine,
        measure: lineMeasure({
          widthPx: width,
          heightPx: height,
          thicknessPx: stroke.thicknessPx,
        }),
      };
};

const paintsBoxFill = (block: TextBoxBlock): boolean =>
  block.fillColor !== undefined || block.fillGradient !== undefined;

/** As the builder reads the outline: an unnamed dash is solid. */
const paintsBoxOutline = (block: TextBoxBlock): boolean =>
  block.outlineWidth !== undefined &&
  block.outlineWidth > 0 &&
  presetDashForOutlineAttr(block.outlineStyle) !== "none";

const visitBlock = (
  block: FlowBlock,
  { pages, story, fields, owner, label, enclosing, into }: BlockVisit,
  shown: Shown = WHOLE,
): void => {
  const blockId = String(block.id);
  const scopes = [blockId, ...enclosing] as const;
  const place = { pages, story, owner, scopes };
  switch (block.kind) {
    case "paragraph": {
      for (const [runIndex, run] of runsShown(block, shown)) {
        if (run.kind === "text") {
          const codePoints = comparableCodePoints(run.text);
          // `w:vanish` text does not print: the model says so, not a report.
          if (run.hidden !== true && codePoints.length > 0) {
            into.push({
              ...place,
              kind: PDF_ITEM_KINDS.text,
              run: runOf(run),
              codePoints,
              item: `${label}text run ${JSON.stringify(snippetOf(run.text))} in block ${blockId}${pmRangeOf(run)}`,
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
              item: `${label}math run ${JSON.stringify(snippetOf(run.plainText))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        if (run.kind === "field") {
          const codePoints = fieldCodePoints(run, { pages, fields });
          if (codePoints.length > 0) {
            into.push({
              ...place,
              kind: PDF_ITEM_KINDS.text,
              run: runOf(run),
              codePoints,
              item: `${label}field ${JSON.stringify(snippetOf(run.instruction ?? run.fieldType))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        if (run.kind !== "image") {
          continue;
        }
        const placement = isFloatingImageRun(run) ? "floating" : "inline";
        if (run.preview === undefined) {
          into.push({
            ...place,
            kind: PDF_ITEM_KINDS.picture,
            run: pictureRunOf(run, runIndex),
            src: run.src,
            item: `${label}${placement} picture in block ${blockId}${pmRangeOf(run)}`,
          });
          continue;
        }
        const shape = previewShape({ ...run, preview: run.preview });
        if (shape !== undefined) {
          into.push({
            ...place,
            kind: PDF_ITEM_KINDS.shape,
            run: pictureRunOf(run, runIndex),
            ...shape,
            item: `${label}${placement} ${run.preview.kind} preview in block ${blockId}${pmRangeOf(run)}`,
          });
        }
      }
      return;
    }
    case "image": {
      if (block.preview === undefined) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.picture,
          run: undefined,
          src: block.src,
          item: `${label}picture block ${blockId}${pmRangeOf(block)}`,
        });
        return;
      }
      const shape = previewShape({ ...block, preview: block.preview });
      if (shape !== undefined) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.shape,
          run: undefined,
          ...shape,
          item: `${label}${block.preview.kind} preview block ${blockId}${pmRangeOf(block)}`,
        });
      }
      return;
    }
    case "table": {
      for (const [rowIndex, row] of block.rows.entries()) {
        // A row's content is on the pages that show the row, not on every
        // page the table reaches.
        const shownOn = rowShownOn(shown, rowIndex, pages);
        // A hidden row is not laid out, as a hidden run is not.
        if (row.hidden === true || shownOn === undefined) {
          continue;
        }
        for (const cell of row.cells) {
          for (const child of cell.blocks) {
            visitBlock(child, {
              pages: shownOn,
              story,
              fields,
              owner,
              label,
              enclosing: scopes,
              into,
            });
          }
        }
      }
      return;
    }
    case "textBox": {
      if (paintsBoxFill(block)) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.shape,
          run: undefined,
          shape: SHAPE_ITEMS.textBoxFill,
          item: `${label}text box ${blockId} fill${pmRangeOf(block)}`,
        });
      }
      if (paintsBoxOutline(block)) {
        into.push({
          ...place,
          kind: PDF_ITEM_KINDS.shape,
          run: undefined,
          shape: SHAPE_ITEMS.textBoxOutline,
          item: `${label}text box ${blockId} outline${pmRangeOf(block)}`,
        });
      }
      for (const child of block.content) {
        visitBlock(child, {
          pages,
          story,
          fields,
          owner,
          label,
          enclosing: scopes,
          into,
        });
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

/** The page whose content is asked about, and what its fields read. */
type ContentPage = FieldSource & { readonly pageIndex: number };

/**
 * Whether a run paints anything on a page. Mirrors {@link visitBlock}, but
 * also counts what it may have no item for (a field that draws on this page
 * but nothing the audit can expect on every page it is on), so a page of only
 * those is a gap rather than a page with nothing to check. A field is judged
 * by the text the audit expects of it there, so one that draws nothing holds
 * nothing.
 */
const runHoldsContent = (run: Run, on: ContentPage): boolean => {
  switch (run.kind) {
    case "text":
      return run.hidden !== true && comparableCodePoints(run.text).length > 0;
    case "math":
      return comparableCodePoints(run.plainText).length > 0;
    case "image":
      return true;
    case "field":
      return fieldCodePointsOn(run, on, on.pageIndex).length > 0;
    case "tab":
    case "lineBreak":
    case "renderedPageBreak":
      return false;
    default: {
      const unreachable: never = run;
      return panic(`unhandled run: ${JSON.stringify(unreachable)}`);
    }
  }
};

const holdsContent = (
  block: FlowBlock,
  on: ContentPage,
  rows?: ReadonlySet<number>,
): boolean => {
  switch (block.kind) {
    case "paragraph":
      return block.runs.some((run) => runHoldsContent(run, on));
    case "image":
      return true;
    case "table":
      return block.rows.some(
        (row, rowIndex) =>
          row.hidden !== true &&
          (rows === undefined || rows.has(rowIndex)) &&
          row.cells.some((cell) =>
            cell.blocks.some((child) => holdsContent(child, on)),
          ),
      );
    case "textBox":
      return (
        paintsBoxFill(block) ||
        paintsBoxOutline(block) ||
        block.content.some((child) => holdsContent(child, on))
      );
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

const shownHoldsContent = (
  { block, shown }: ShownBlock,
  on: ContentPage,
): boolean => {
  switch (shown.kind) {
    case SHOWN.whole:
      return holdsContent(block, on);
    case SHOWN.rows:
      return holdsContent(block, on, new Set(shown.rowPages.keys()));
    case SHOWN.runs:
      return shown.runs.some(([, run]) => runHoldsContent(run, on));
    default:
      shown satisfies never;
      return panic(`unhandled shown part: ${JSON.stringify(shown)}`);
  }
};

type PlacedBlock = {
  readonly block: FlowBlock;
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

/** The body flow's owner namespace: body text and the endnotes it carries. */
const FLOW_OWNER = "";

const pageStoryKey = (pageIndex: number, story: DisplayStoryRef): string =>
  `${String(pageIndex)}|${storyKey(story)}`;

const storyKey = (story: DisplayStoryRef): string => {
  switch (story.kind) {
    case "body":
      return story.kind;
    case "header":
    case "footer":
      return `${story.kind}:${story.rId ?? ""}`;
    case "footnote":
    case "endnote":
      return `${story.kind}:${String(story.id)}`;
    default: {
      const unreachable: never = story;
      return panic(`unhandled story: ${JSON.stringify(unreachable)}`);
    }
  }
};

/**
 * The namespace a story's paint on a page is owned under. Block ids restart in
 * every story, and a header, footer or footnote is painted whole on each page
 * that shows it, so its paint is owned per page and per story; the body flow's
 * blocks are unique across it and may split over pages, so they share one.
 */
const ownerOf = (story: DisplayStoryRef, pageIndex: number): string => {
  switch (story.kind) {
    case "body":
    case "endnote":
      return FLOW_OWNER;
    case "header":
    case "footer":
    case "footnote":
      return `${String(pageIndex)}|${storyKey(story)}|`;
    default: {
      const unreachable: never = story;
      return panic(`unhandled story: ${JSON.stringify(unreachable)}`);
    }
  }
};

type ShownBlock = { readonly block: FlowBlock; readonly shown: Shown };

type PageStory = {
  readonly story: DisplayStoryRef;
  readonly parts: readonly ShownBlock[];
};

const wholly = (blocks: readonly FlowBlock[]): ShownBlock[] =>
  blocks.map((block) => ({ block, shown: WHOLE }));

const headerFooterStory = (
  kind: "header" | "footer",
  content: HeaderFooterContent | undefined,
): PageStory[] =>
  content === undefined
    ? []
    : [
        {
          story: { kind, rId: content.rId ?? null },
          parts: wholly(content.blocks),
        },
      ];

/** A line's runs as the painter slices them, by their index in the paragraph. */
const lineRuns = (block: ParagraphBlock, line: MeasuredLine): IndexedRun[] => {
  const indexes: number[] = [];
  for (let index = line.fromRun; index <= line.toRun; index += 1) {
    if (block.runs[index] !== undefined) {
      indexes.push(index);
    }
  }
  return sliceRunsForLine(block, line).map((run, at) => [
    indexes[at] ?? panic(`line run ${String(at)} has no paragraph run`),
    run,
  ]);
};

/**
 * What of a note one page's window shows, by the heights the window is cut
 * at: whole lines of a paragraph, whole rows of a table, whole other blocks.
 */
const windowParts = (
  content: FootnoteContent,
  window: FootnoteWindow,
  pageIndex: number,
): ShownBlock[] => {
  const extents = footnoteBlockExtents(content);
  return content.blocks.flatMap((block, index): ShownBlock[] => {
    const extent = extents.at(index);
    const measure = content.measures.at(index);
    // The builder reports a block it has no measure for on each page.
    if (extent === undefined || measure === undefined) {
      return [{ block, shown: WHOLE }];
    }
    const shows = (part: number): boolean => {
      const bottom = extent.partBottoms.at(part);
      return bottom !== undefined && footnoteWindowShows(window, bottom);
    };
    if (block.kind === "paragraph" && measure.kind === "paragraph") {
      const lines = measure.lines.filter((_, line) => shows(line));
      if (lines.length === measure.lines.length) {
        return [{ block, shown: WHOLE }];
      }
      return lines.length === 0
        ? []
        : [
            {
              block,
              shown: {
                kind: SHOWN.runs,
                runs: lines.flatMap((line) => lineRuns(block, line)),
              },
            },
          ];
    }
    if (block.kind === "table" && measure.kind === "table") {
      const rowPages = new Map<number, ReadonlySet<number>>();
      for (const row of measure.rows.keys()) {
        if (shows(row)) {
          rowPages.set(row, new Set([pageIndex]));
        }
      }
      return rowPages.size === 0
        ? []
        : [{ block, shown: { kind: SHOWN.rows, rowPages } }];
    }
    return footnoteWindowShows(window, extent.bottom)
      ? [{ block, shown: WHOLE }]
      : [];
  });
};

/**
 * Records each field run's text as the lines holding it were measured, pairing
 * a cell's or text box's blocks with their measures by index, as the builder
 * pairs them.
 */
const collectFieldTexts = (
  block: FlowBlock,
  measure: Measure | undefined,
  into: Map<FieldRun, MeasuredFieldText>,
): void => {
  switch (block.kind) {
    case "paragraph":
      if (measure?.kind === "paragraph") {
        for (const line of measure.lines) {
          for (const [run, shown] of lineFieldText(block, line)) {
            // A story painted on several pages is read for each of them.
            const goesOn = shown.type === "fixed" && shown.piece?.from;
            const before = goesOn ? into.get(run) : undefined;
            into.set(run, joinFieldPiece(before, shown));
          }
        }
      }
      return;
    case "table":
      if (measure?.kind === "table") {
        for (const [rowIndex, row] of block.rows.entries()) {
          const rowMeasure = measure.rows.at(rowIndex);
          for (const [cellIndex, cell] of row.cells.entries()) {
            const cellMeasures = rowMeasure?.cells.at(cellIndex)?.blocks;
            for (const [childIndex, child] of cell.blocks.entries()) {
              collectFieldTexts(child, cellMeasures?.at(childIndex), into);
            }
          }
        }
      }
      return;
    case "textBox":
      if (measure?.kind === "textBox") {
        for (const [childIndex, child] of block.content.entries()) {
          collectFieldTexts(child, measure.innerMeasures.at(childIndex), into);
        }
      }
      return;
    case "image":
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

const collectContentFieldTexts = (
  { blocks, measures }: Pick<HeaderFooterContent, "blocks" | "measures">,
  into: Map<FieldRun, MeasuredFieldText>,
): void => {
  for (const [index, block] of blocks.entries()) {
    collectFieldTexts(block, measures.at(index), into);
  }
};

/** Every field run's measured text, across the body and the furniture. */
const measuredFieldTexts = (
  laidOut: Pick<HeadlessLayoutResult, "layout" | "blockLookup" | "furniture">,
): LineFieldText => {
  const texts = new Map<FieldRun, MeasuredFieldText>();
  for (const { block, measure } of laidOut.blockLookup.values()) {
    collectFieldTexts(block, measure, texts);
  }
  for (const page of laidOut.layout.pages) {
    const { headerContent, footerContent } = selectForPage(
      page,
      laidOut.furniture,
    );
    for (const content of [headerContent, footerContent]) {
      if (content !== undefined) {
        collectContentFieldTexts(
          {
            blocks: content.blocks.map((block) =>
              block.kind === "paragraph" ? asMeasured(block) : block,
            ),
            measures: content.measures,
          },
          texts,
        );
      }
    }
  }
  for (const content of laidOut.furniture.footnoteContentById?.values() ?? []) {
    collectContentFieldTexts(content, texts);
  }
  return texts;
};

/** The furniture stories one page paints, by the builder's own selection. */
const pageStories = (
  page: HeadlessLayoutResult["layout"]["pages"][number],
  pageIndex: number,
  furniture: HeadlessLayoutResult["furniture"],
): PageStory[] => {
  const selected = selectForPage(page, furniture);
  const footnotes = (page.footnoteIds ?? []).flatMap((noteId) => {
    // A body that was not supplied is reported by the builder for the page.
    const content = furniture.footnoteContentById?.get(noteId);
    if (content === undefined) {
      return [];
    }
    const story: DisplayStoryRef = { kind: "footnote", id: noteId };
    // A note continued across pages shows each page the slice of it that the
    // page's window holds; the builder paints no line outside that slice.
    const window = page.footnoteWindows?.find(
      (candidate) => candidate.noteId === noteId,
    );
    const parts =
      window === undefined
        ? wholly(content.blocks)
        : windowParts(content, window, pageIndex);
    return [{ story, parts }];
  });
  return [
    ...headerFooterStory("header", selected.headerContent),
    ...headerFooterStory("footer", selected.footerContent),
    ...footnotes,
  ];
};

/**
 * Every item the layout places, and every part of the body the audit could
 * not enumerate.
 *
 * A paragraph or table split across pages has a fragment on each, so body
 * items are collected per block over the union of its fragments rather than
 * per fragment. A paragraph's items carry every page the paragraph appears on;
 * a table row's carry the pages that show that row. A header or footer is
 * painted whole on each of its pages, and a footnote as the slice of it each
 * page shows, so their items are collected per page.
 */
export const layoutInventory = (
  laidOut: Pick<
    HeadlessLayoutResult,
    "layout" | "blockLookup" | "furniture" | "unsupported"
  >,
): LayoutInventory => {
  const gaps: AuditGap[] = [];
  if (laidOut.layout.pages.length === 0) {
    gaps.push({ kind: AUDIT_GAPS.noPages });
  }
  for (const gap of laidOut.unsupported) {
    if (gap.kind === HEADLESS_LAYOUT_GAPS.unplacedField) {
      gaps.push({
        kind: AUDIT_GAPS.unplacedField,
        pmStart: gap.pmStart,
        detail: gap.detail,
      });
    }
  }
  const totalPages = laidOut.layout.pages.length;
  const sectionPageCounts = buildSectionPageCounts(laidOut.layout.pages);
  const fields = {
    pages: new Map(
      laidOut.layout.pages.map((page, pageIndex) => [
        pageIndex,
        layoutPageFieldContext({
          page,
          totalPages,
          sectionPageCounts,
          runningStyleReferences: laidOut.furniture.runningStyleReferences,
        }),
      ]),
    ),
    texts: measuredFieldTexts(laidOut),
  };
  const blocks = new Map<string, PlacedBlock>();
  /** Each page's flow stories that hold content, by page and story. */
  const flowContent = new Map<
    string,
    { readonly pageIndex: number; readonly story: DisplayStoryRef }
  >();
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
      const placed = blocks.get(blockId) ?? {
        block: entry.block,
        story:
          entry.noteStory === undefined
            ? BODY_STORY
            : { kind: entry.noteStory.kind, id: entry.noteStory.noteId },
        pages: new Set<number>(),
        rowPages: new Map<number, Set<number>>(),
      };
      if (holdsContent(entry.block, { fields, pageIndex }, rows)) {
        flowContent.set(pageStoryKey(pageIndex, placed.story), {
          pageIndex,
          story: placed.story,
        });
      }
      placed.pages.add(pageIndex);
      for (const row of rows ?? []) {
        const shownOn = placed.rowPages.get(row) ?? new Set<number>();
        shownOn.add(pageIndex);
        placed.rowPages.set(row, shownOn);
      }
      blocks.set(blockId, placed);
    }
  }
  const items: PlacedItem[] = [];
  for (const { block, story, pages, rowPages } of blocks.values()) {
    visitBlock(
      block,
      {
        pages,
        story,
        fields,
        owner: FLOW_OWNER,
        label: "",
        enclosing: [],
        into: items,
      },
      block.kind === "table" ? { kind: SHOWN.rows, rowPages } : WHOLE,
    );
  }
  const flowItems = new Set(
    items.flatMap(({ pages, story }) =>
      [...pages].map((pageIndex) => pageStoryKey(pageIndex, story)),
    ),
  );
  for (const [key, { pageIndex, story }] of flowContent) {
    if (!flowItems.has(key)) {
      gaps.push({ kind: AUDIT_GAPS.unenumeratedContent, pageIndex, story });
    }
  }
  for (const [pageIndex, page] of laidOut.layout.pages.entries()) {
    for (const { story, parts } of pageStories(
      page,
      pageIndex,
      laidOut.furniture,
    )) {
      const visit: BlockVisit = {
        pages: new Set([pageIndex]),
        story,
        fields,
        owner: ownerOf(story, pageIndex),
        label: `${storyKey(story)}: `,
        enclosing: [],
        into: items,
      };
      const before = items.length;
      for (const { block, shown } of parts) {
        visitBlock(block, visit, shown);
      }
      if (
        items.length === before &&
        parts.some((part) => shownHoldsContent(part, { fields, pageIndex }))
      ) {
        gaps.push({ kind: AUDIT_GAPS.unenumeratedContent, pageIndex, story });
      }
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

/** Primitives no block region claims: page furniture. */
const UNOWNED = "";

/**
 * What the display list paints, by the owner namespace plus the block whose
 * region holds it: the item it is painted for, as far as the builder names it.
 */
type DrawnContent = {
  /** Painted code points. */
  readonly glyphs: Map<string, Bag>;
  /** Image primitives, by owner, page and bytes. */
  readonly pictures: Bag;
  /** Chart or diagram backdrops, by owner and page. */
  readonly previews: Bag;
  /** Straight strokes, by owner, page and measure. */
  readonly straightLines: Bag;
  /** Filled primitives: a text box's own are its fill. */
  readonly fills: Bag;
  /** Stroked primitives: a text box's own are its outline. */
  readonly strokes: Bag;
};

const sameColor = (left: DisplayColor, right: DisplayColor): boolean =>
  left.r === right.r &&
  left.g === right.g &&
  left.b === right.b &&
  left.a === right.a;

/** The story and block a primitive is painted for. */
type Owner = { readonly namespace: string; readonly blockId: string };

const ownerKey = ({ namespace, blockId }: Owner): string => namespace + blockId;

/**
 * Paint of one block on one page, so a picture is never matched by paint
 * another page holds.
 */
const pageKey = (owner: string, pageIndex: number): string =>
  `${owner}@${String(pageIndex)}|`;

/**
 * Which story and block own each of a list of primitives: the innermost
 * region with a block id whose range covers it, in the story the innermost
 * region naming one (a slot, a note, or a model range) places it in.
 */
const primitiveOwners = (
  primitiveCount: number,
  regions: readonly DisplayHitRegion[],
  pageIndex: number,
  outer: Owner,
): Owner[] => {
  const owners: Owner[] = Array.from({ length: primitiveCount }, () => outer);
  const claim = (region: DisplayHitRegion, inherited: Owner): void => {
    const story = region.model?.story ?? region.model?.pmRange?.story;
    const namespace =
      story === undefined ? inherited.namespace : ownerOf(story, pageIndex);
    const owner: Owner = {
      namespace,
      blockId:
        region.model?.blockId ??
        (namespace === inherited.namespace ? inherited.blockId : UNOWNED),
    };
    for (let index = region.from; index < region.to; index += 1) {
      owners[index] = owner;
    }
    for (const child of region.children) {
      claim(child, owner);
    }
  };
  for (const region of regions) {
    claim(region, outer);
  }
  return owners;
};

const drawnContent = (list: DisplayList): DrawnContent => {
  const drawn: DrawnContent = {
    glyphs: new Map(),
    pictures: new Bag(),
    previews: new Bag(),
    straightLines: new Bag(),
    fills: new Bag(),
    strokes: new Bag(),
  };
  const collect = (
    primitive: DisplayPrimitive,
    owner: Owner,
    pageIndex: number,
  ): void => {
    const key = ownerKey(owner);
    switch (primitive.kind) {
      case "glyphRun": {
        const bag = drawn.glyphs.get(key) ?? new Bag();
        for (const codePoint of comparableCodePoints(primitive.text)) {
          bag.add(codePoint);
        }
        drawn.glyphs.set(key, bag);
        return;
      }
      case "image":
        drawn.pictures.add(pageKey(key, pageIndex) + String(primitive.image));
        return;
      case "rect":
        if (primitive.fill !== undefined) {
          if (sameColor(primitive.fill, PREVIEW_BACKGROUND)) {
            drawn.previews.add(pageKey(key, pageIndex));
          }
          drawn.fills.add(key);
        }
        if (primitive.stroke !== undefined) {
          drawn.strokes.add(key);
        }
        return;
      case "polygon":
        drawn.fills.add(key);
        return;
      case "line":
        drawn.straightLines.add(
          pageKey(key, pageIndex) +
            lineMeasure({
              widthPx: primitive.x2Px - primitive.x1Px,
              heightPx: primitive.y2Px - primitive.y1Px,
              thicknessPx: primitive.stroke.thicknessPx,
            }),
        );
        drawn.strokes.add(key);
        return;
      case "polyline":
        drawn.strokes.add(key);
        return;
      case "clipGroup":
      case "rotateGroup": {
        // A clip or a transform carries its own regions over its children: a
        // footnote continued across pages is painted inside a clip, as its
        // page's slice, and a rotated text box's paragraphs inside a transform.
        const owners = primitiveOwners(
          primitive.children.length,
          primitive.regions,
          pageIndex,
          owner,
        );
        for (const [index, child] of primitive.children.entries()) {
          collect(child, owners[index] ?? owner, pageIndex);
        }
        return;
      }
      case "opacityGroup":
        for (const child of primitive.children) {
          collect(child, owner, pageIndex);
        }
        return;
      default: {
        const unreachable: never = primitive;
        panic(`unhandled display primitive: ${JSON.stringify(unreachable)}`);
      }
    }
  };
  const unowned: Owner = { namespace: FLOW_OWNER, blockId: UNOWNED };
  for (const [pageIndex, page] of list.pages.entries()) {
    const owners = primitiveOwners(
      page.primitives.length,
      page.regions,
      pageIndex,
      unowned,
    );
    for (const [index, primitive] of page.primitives.entries()) {
      collect(primitive, owners[index] ?? unowned, pageIndex);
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

const isBlockConstruct = (construct: UnsupportedConstruct): boolean =>
  CONSTRUCT_CLASSES[construct] === REPORT_CLASSES.integrity;

const isItemConstruct = (
  placed: PlacedItem,
  construct: UnsupportedConstruct,
): boolean => {
  const constructs =
    placed.kind === PDF_ITEM_KINDS.shape
      ? ITEM_CONSTRUCTS[placed.shape]
      : ITEM_CONSTRUCTS[placed.kind];
  return constructs.some((candidate) => candidate === construct);
};

/** Which of its block's own paints an item is, where the block has several. */
const partOf = (placed: PlacedItem): DisplayUnsupportedItemPart | undefined =>
  placed.kind === PDF_ITEM_KINDS.shape &&
  placed.shape !== SHAPE_ITEMS.preview &&
  placed.shape !== SHAPE_ITEMS.straightLine
    ? placed.shape
    : undefined;

/** Whether a report names this item, by story, block, and run or part. */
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
  if (item.blockId !== placed.scopes[0] || item.part !== partOf(placed)) {
    return false;
  }
  return item.run === undefined || placed.run === undefined
    ? item.run === placed.run
    : sameRun(item.run, placed.run);
};

/** The class of the report that names the item, if one does. */
type ClaimReport = (placed: PlacedItem) => ReportClass | undefined;

/**
 * Accounts for a missing item with a report that names it. A report that a
 * block was not painted covers all of it, whatever else names the item; a
 * report about one item is spent on it.
 */
const reportClaims = (
  unsupported: readonly DisplayUnsupported[],
): ClaimReport => {
  const spent = new Set<number>();
  return (placed) => {
    const naming = unsupported.flatMap((report, index) =>
      namesItem(report, placed) ? [{ report, index }] : [],
    );
    if (naming.some(({ report }) => isBlockConstruct(report.construct))) {
      return REPORT_CLASSES.integrity;
    }
    const unspent = naming.find(({ index }) => !spent.has(index));
    if (unspent === undefined) {
      return undefined;
    }
    spent.add(unspent.index);
    return CONSTRUCT_CLASSES[unspent.report.construct];
  };
};

const firstPage = (pages: ReadonlySet<number>): number => Math.min(...pages);

/** Code unit order: a total order that no locale can change. */
const compareStrings = (left: string, right: string): number =>
  Number(left > right) - Number(left < right);

const pagesOf = ({ pages }: ItemPlace): number[] =>
  [...pages].toSorted((left, right) => left - right);

/**
 * The keys a text item's glyphs or a picture's image are counted under, its
 * own block first: the builder names the block it paints, not the run, and
 * paints a picture floating in a nested table with the outermost one.
 */
const ownedScopes = ({ owner, scopes }: ItemPlace): string[] =>
  scopes.map((scope) => owner + scope);

/** Whether the item is drawn, consuming what it was matched against. */
const claimDrawn = (
  placed: PlacedItem,
  drawn: DrawnContent,
  imageOf: AuditableExport["imageOf"],
): boolean => {
  switch (placed.kind) {
    case PDF_ITEM_KINDS.text: {
      let complete = true;
      for (const codePoint of placed.codePoints) {
        const found = ownedScopes(placed).some(
          (key) => drawn.glyphs.get(key)?.take(codePoint) === true,
        );
        complete &&= found;
      }
      return complete;
    }
    case PDF_ITEM_KINDS.picture: {
      const image = imageOf(placed.src);
      return (
        image !== undefined &&
        pagesOf(placed).some((pageIndex) =>
          ownedScopes(placed).some((key) =>
            drawn.pictures.take(pageKey(key, pageIndex) + String(image)),
          ),
        )
      );
    }
    case PDF_ITEM_KINDS.shape:
      switch (placed.shape) {
        case SHAPE_ITEMS.preview:
          return pagesOf(placed).some((pageIndex) =>
            drawn.previews.take(pageKey(ownKey(placed), pageIndex)),
          );
        case SHAPE_ITEMS.straightLine:
          return pagesOf(placed).some((pageIndex) =>
            drawn.straightLines.take(
              pageKey(ownKey(placed), pageIndex) + placed.measure,
            ),
          );
        case SHAPE_ITEMS.textBoxFill:
          return drawn.fills.take(ownKey(placed));
        case SHAPE_ITEMS.textBoxOutline:
          return drawn.strokes.take(ownKey(placed));
        default: {
          const unreachable: never = placed;
          return panic(`unhandled shape item: ${JSON.stringify(unreachable)}`);
        }
      }
    default: {
      const unreachable: never = placed;
      return panic(`unhandled placed item: ${JSON.stringify(unreachable)}`);
    }
  }
};

const CLAIMS = {
  drawn: "drawn",
  reported: "reported",
  dropped: "dropped",
} as const;

type ClaimedItem = { readonly placed: PlacedItem } & (
  | { readonly claim: typeof CLAIMS.drawn | typeof CLAIMS.dropped }
  | { readonly claim: typeof CLAIMS.reported; readonly by: ReportClass }
);

/**
 * The display list an audit reads, with the builder's own identity for each
 * picture source: a picture is matched by the table entry the builder painted
 * it from, converted or not, never by a second reading of its source.
 */
type ListedExport = Pick<AuditableExport, "list" | "imageOf">;

/**
 * How the display list accounts for each placed item, in the order given:
 * reported by a construct that can drop it, naming it, or drawn, or neither.
 */
const claimItems = (
  items: readonly PlacedItem[],
  { list, imageOf }: ListedExport,
): ClaimedItem[] => {
  const drawn = drawnContent(list);
  const reported = reportClaims(list.unsupported);
  // Items claim in an order of their own content, never the order given:
  // glyphs name their block but not their run, so items of one block contend
  // for them, and identical items are interchangeable. An item on one page
  // claims before one that may be on several, so the paint it was matched
  // against cannot be taken by an item of a split block.
  const ordered = items
    .map((placed, index) => ({
      placed,
      index,
      identity: JSON.stringify({ ...placed, pages: pagesOf(placed) }),
    }))
    .toSorted(
      (left, right) =>
        left.placed.pages.size - right.placed.pages.size ||
        compareStrings(left.identity, right.identity),
    );
  // A reported item is set aside before any is matched against paint, so it
  // cannot take the paint of an identical item drawn beside it.
  const claims = new Map<number, ClaimedItem>();
  for (const { placed, index } of ordered) {
    const by = reported(placed);
    if (by !== undefined) {
      claims.set(index, { placed, claim: CLAIMS.reported, by });
    }
  }
  const unreported = ordered.filter(({ index }) => !claims.has(index));
  for (const { placed, index } of unreported) {
    claims.set(index, {
      placed,
      claim: claimDrawn(placed, drawn, imageOf) ? CLAIMS.drawn : CLAIMS.dropped,
    });
  }
  return items.map(
    (_, index) =>
      claims.get(index) ?? panic(`item ${String(index)} was not claimed`),
  );
};

/** The dropped items in page order, in layout order within a page. */
const dropsOf = (claimed: readonly ClaimedItem[]): SilentDrop[] =>
  claimed
    .flatMap(({ placed, claim }) =>
      claim === CLAIMS.dropped
        ? [
            {
              pageIndex: firstPage(placed.pages),
              kind: placed.kind,
              layer: PDF_AUDIT_LAYERS.displayList,
              item: placed.item,
            },
          ]
        : [],
    )
    .toSorted((left, right) => left.pageIndex - right.pageIndex);

/**
 * Stories with items of which a report excuses every one, at least one of
 * them a layout or builder integrity failure, so nothing in them was checked:
 * a header, footer or footnote on one page, or a flow story (the body, an
 * endnote) over the whole document. A story of only known gaps, such as a
 * header of one picture in a format no backend draws, is the export's own
 * report working as designed.
 */
const excusedStories = (claimedItems: readonly ClaimedItem[]): AuditGap[] => {
  const stories = new Map<
    string,
    {
      readonly pageIndex: number;
      readonly story: DisplayStoryRef;
      readonly excused: boolean;
      readonly integrity: boolean;
    }
  >();
  for (const claimed of claimedItems) {
    const { placed } = claimed;
    const key = placed.owner + storyKey(placed.story);
    const pageIndex = firstPage(placed.pages);
    const seen = stories.get(key);
    stories.set(key, {
      pageIndex: Math.min(seen?.pageIndex ?? pageIndex, pageIndex),
      story: placed.story,
      excused: (seen?.excused ?? true) && claimed.claim === CLAIMS.reported,
      integrity:
        (seen?.integrity ?? false) ||
        (claimed.claim === CLAIMS.reported &&
          claimed.by === REPORT_CLASSES.integrity),
    });
  }
  return [...stories.values()].flatMap(
    ({ pageIndex, story, excused, integrity }) =>
      excused && integrity
        ? [{ kind: AUDIT_GAPS.excusedStory, pageIndex, story }]
        : [],
  );
};

/**
 * The first hop: every placed item has primitives in the display list, or the
 * display list reports a construct that can drop it, naming it; and no story
 * is excused whole by a layout or builder integrity report.
 */
export const displayListFindings = (
  items: readonly PlacedItem[],
  listed: ListedExport,
): AuditFindings => {
  const claimed = claimItems(items, listed);
  return { drops: dropsOf(claimed), gaps: excusedStories(claimed) };
};

export const displayListDrops = (
  items: readonly PlacedItem[],
  listed: ListedExport,
): readonly SilentDrop[] => displayListFindings(items, listed).drops;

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
  /** What the layout wrapped: the parser's own error for a refused package. */
  cause?: unknown;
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
  /** The builder's own image table entry for each picture source. */
  readonly imageOf: HeadlessDisplayList["imageOf"];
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
        new PdfExportFailedError({
          message: describeError(built.error),
          cause: built.error.cause,
        }),
      );
    }
    const { laidOut, list, imageOf } = built.value;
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
    return Result.ok({ laidOut, list, imageOf, written: written.value });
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
  imageOf,
  written,
}: AuditableExport): Result<AuditFindings, PdfStructureError> => {
  const { items, gaps } = layoutInventory(laidOut);
  const listed = displayListFindings(items, { list, imageOf });
  return pdfDrops(list, written).map((painted) => ({
    drops: [...listed.drops, ...painted],
    gaps: [...gaps, ...listed.gaps],
  }));
};

export type PdfExportAudit =
  | {
      readonly status: "export-failed";
      readonly reason: string;
      readonly cause?: unknown;
    }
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
    return {
      status: "export-failed",
      reason: exported.error.message,
      cause: exported.error.cause,
    };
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
