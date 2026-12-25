/**
 * Lay a `.docx` package out to pages without a browser.
 *
 * The editor reaches `Layout` through `controller/layoutPipeline.ts`, which
 * needs an `EditorState`, a painter and a live DOM. Export, agents and CI need
 * the same pages with none of that, so this module walks the four pure stages
 * directly: parse, project to ProseMirror, flatten to flow blocks, measure and
 * paginate.
 *
 * ## The other stories
 *
 * Headers, footers and notes are separate OOXML stories that the editor
 * lays out as their own ProseMirror views, but no conversion needs a view:
 * `convertHeaderFooterToContent`, `buildFootnoteContentMap` and
 * `prepareEndnoteAreas` run the same `toFlowBlocks → measureBlocks` chain the
 * body runs. This entry therefore lays them out too: headers, footers and
 * footnotes come back as {@link HeadlessLayoutResult.furniture}, and endnotes
 * paginate with the body, so an export paints the pages the editor paints
 * rather than bare bodies.
 *
 * What this entry still does not do is push the body down for a header taller
 * than its margin: the editor's margin clearing lives in the controller, and a
 * document whose header overflows its margin will overlap the body here.
 *
 * ## Measurement
 *
 * Layout is only as good as the installed `MeasureProvider`. The caller
 * installs one (`installHeadlessMeasureProvider` for a server, the canvas
 * backend in a browser); this module refuses to guess, because a silently
 * wrong provider produces a plausible layout that is wrong everywhere.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";
import { createHash } from "node:crypto";
import type { Node as PMNode } from "prosemirror-model";

import type { DocumentFeatures } from "./display-list/build/buildDisplayList";
import type { PageFurnitureInputs } from "./display-list/build/furniture";
import { resolveDocumentGridLinePitch } from "./docx/documentGrid";
import { createParseWarningCollector } from "./docx/parseContext";
import { parseDocx } from "./docx/parser";
import { formatParseWarnings } from "./docx/parseWarningMessage";
import { buildBookmarkPageMap } from "./fields/bookmarkPages";
import { bookmarkRanges } from "./fields/bookmarkRanges";
import { buildBookmarkText } from "./fields/bookmarkText";
import { DEFAULT_FIELD_CLOCK, type FieldClock } from "./fields/fieldClock";
import { createFlowPlaces } from "./fields/flowPlaces";
import {
  buildNotePlaces,
  buildStoryFieldValues,
  fieldValuesEqual,
  type NoteFieldInputs,
  noteFieldsSettled,
  type NoteStoryFields,
  resolveFieldValues,
  resolveNoteFieldValues,
  type SharedFieldInputs,
  type StoryFieldInputs,
  unplacedNoteFieldInputs,
} from "./fields/resolveFieldValues";
import {
  collectRunningStyleReferences,
  type RunningStyleReferences,
} from "./fields/runningStyleReferences";
import { buildSectionPageCounts } from "./fields/sectionPageCounts";
import { buildSeqValues } from "./fields/seqValues";
import { buildDocumentFontFacts } from "./fonts/documentFontFacts";
import { type EmbeddedFont, extractEmbeddedFonts } from "./fonts/embeddedFonts";
import { buildFontAlternates } from "./fonts/fontAlternates";
import {
  prepareEndnoteAreas,
  resolveEndnotePosition,
  spliceEndnoteAreas,
  trailingEndnoteIds,
} from "./layout-bridge/convert/endnoteLayout";
import {
  buildFootnoteContentMap,
  collectFootnoteRefs,
  type ConvertFootnoteOptions,
  measureFootnoteSeparatorBand,
  remapNoteMarkerText,
} from "./layout-bridge/convert/footnoteLayout";
import { pushesBodyAlike } from "./layout-bridge/convert/headerFooterBodyClearance";
import {
  convertHeaderFooterToContent,
  type HeaderFooterMetrics,
} from "./layout-bridge/convert/headerFooterLayout";
import { resolveNoteLabels } from "./layout-bridge/convert/noteNumbering";
import { toFlowBlocks } from "./layout-bridge/convert/toFlowBlocks";
import type { ToFlowBlocksOptions } from "./layout-bridge/convert/toFlowBlocks";
import { WORD_UNSPECIFIED_FONT_SIZE } from "./layout-bridge/convert/wordFontSize";
import { getColumns } from "./layout-bridge/sectionColumns";
import {
  footnoteHeadHeights,
  settleFootnoteContinuation,
} from "./layout-engine/footnoteContinuation";
import { resolveSectionHeaderFooterRefs } from "./layout-engine/headerFooterRefs";
import { layoutResolvedDocument } from "./layout-engine/layoutResolvedDocument";
import { collectRequestedHyphenationDictionaries } from "./layout-engine/measure/hyphenationDictionaries";
import { preloadHyphenationDictionaries } from "./layout-engine/measure/hyphenationPreload";
import { measureBlocks } from "./layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "./layout-engine/measure/measureParagraph";
import { getMeasureProvider } from "./layout-engine/measure/measureProvider";
import { settleBodyFloatingWrap } from "./layout-engine/measure/raisedTableWrap";
import type { ResolvedFlowBlock } from "./layout-engine/paragraphSpacing";
import { FOOTNOTE_ENTRY_MARGIN_BOTTOM } from "./layout-engine/types";
import type {
  FieldTextValues,
  FlowBlock,
  FootnoteContent,
  HeaderFooterContent,
  Layout,
  LayoutOptions,
  Measure,
} from "./layout-engine/types";
import type { BlockLookup } from "./layout-painter/index";
import {
  attachAuthoredMarginsToLayoutPages,
  resolveBodyPageGeometry,
} from "./paged-layout/bodyPageGeometry";
import {
  type DocumentLayoutSettings,
  resolveDocumentLayoutSettings,
} from "./paged-layout/documentLayoutSettings";
import {
  getMargins,
  getPageNumbering,
  getPageSize,
} from "./paged-layout/sectionGeometry";
import { toProseDoc } from "./prosemirror/conversion/toProseDoc";
import { needsShaping } from "./shaping/placeRun";
import { getShaper } from "./shaping/shaper";
import type {
  Document,
  Footnote,
  HeaderFooter,
  NumberFormat,
  Watermark,
} from "./types/document";
import type { NoteStoryKey } from "./types/editor-story";
import { type DocxInput, toArrayBuffer } from "./utils/docxInput";
import { ordersRightToLeft } from "./utils/scriptSegments";
import { getDocumentWatermark } from "./watermark/index";

/**
 * Constructs the painter takes from render options rather than from `Layout`.
 *
 * Imported from the display-list producer rather than restated, so a feature
 * added there cannot silently go unreported here: the producer derives the
 * shape from its own gap list, and this module has to fill whatever that list
 * names.
 */
export type DocumentPaintFeatures = DocumentFeatures;

/**
 * A story this entry does not paginate, named so a caller can see the hole.
 * Every story is laid out now, so `story` admits none; a story that stops
 * being laid out widens it again, and {@link UNPAGINATED_STORIES} must name it.
 */
export const HEADLESS_LAYOUT_GAPS: {
  readonly unpaginatedStory: "unpaginatedStory";
  readonly unsettledFields: "unsettledFields";
  readonly unplacedField: "unplacedField";
} = {
  unpaginatedStory: "unpaginatedStory",
  unsettledFields: "unsettledFields",
  unplacedField: "unplacedField",
} as const;

export type HeadlessLayoutGap =
  | {
      readonly kind: typeof HEADLESS_LAYOUT_GAPS.unpaginatedStory;
      readonly story: never;
      readonly detail: string;
    }
  | {
      /**
       * The layouts ran out before fields and header and footer heights
       * stopped moving. Every field still paints the text it was measured at.
       */
      readonly kind: typeof HEADLESS_LAYOUT_GAPS.unsettledFields;
      readonly layouts: number;
      readonly detail: string;
    }
  | {
      /**
       * A field in a table row split over pages whose line no part of the row
       * holds. It paints its value for the row's first page.
       */
      readonly kind: typeof HEADLESS_LAYOUT_GAPS.unplacedField;
      readonly pmStart: number;
      readonly detail: string;
    };

const HeadlessLayoutErrorBase: TaggedErrorClass<"HeadlessLayoutError"> =
  TaggedError("HeadlessLayoutError");

export class HeadlessLayoutError extends HeadlessLayoutErrorBase<{
  message: string;
  cause?: unknown;
}> {}

export type HeadlessLayoutOptions = {
  /** Gap between pages. Only a viewer cares; export passes 0. */
  readonly pageGap?: number;
  /**
   * The instant, time zone and locale every `DATE` and `TIME` field, in any
   * story, is evaluated with. Defaults to {@link DEFAULT_FIELD_CLOCK}, never
   * to the process's clock, zone or locale, so a layout depends only on its
   * arguments.
   */
  readonly clock?: FieldClock;
};

export type HeadlessLayoutResult = {
  readonly layout: Layout;
  /** Block and measure per fragment `blockId`, as the painter expects them. */
  readonly blockLookup: BlockLookup;
  readonly document: Document;
  /**
   * The editable projection the pages were laid out from. Returned because a
   * fragment addresses its content by ProseMirror range, so reading a page's
   * text (`getPageTextFromLayout`) is impossible without it.
   */
  readonly proseDoc: PMNode;
  /**
   * Whether the package authors constructs that reach the editor's painter
   * through render options rather than through `Layout`. A display-list
   * producer cannot see them, and needs to know whether it is reporting a real
   * gap or a construct the document never had.
   */
  readonly documentFeatures: DocumentPaintFeatures;
  /**
   * The page furniture, in the shapes `buildDisplayList` takes: page borders,
   * the watermark, the header and footer stories by relationship id, and the
   * footnote bodies by note id. Spread it into the builder's options and the
   * exported pages carry what the editor's pages carry.
   */
  readonly furniture: PageFurnitureInputs;
  /**
   * The package's own font faces, de-obfuscated. Empty when `fontTable.xml`
   * declares no embedded face, so a backend that finds nothing here knows the
   * document expects host fonts rather than that extraction was skipped.
   */
  readonly embeddedFonts: readonly EmbeddedFont[];
  readonly unsupported: readonly HeadlessLayoutGap[];
};

/**
 * Stories this entry still does not lay out, keyed by story so the map is total
 * over the union. `satisfies Record<…>` is what makes it total in both
 * directions: a story left unpaginated but unlisted is a compile error rather
 * than content that vanishes without a report, and a story that starts being
 * laid out cannot keep a stale entry, because removing it narrows the union.
 *
 * None is left: endnotes, the last, paginate with the body.
 */
const UNPAGINATED_STORIES = {} as const satisfies Record<
  Extract<
    HeadlessLayoutGap,
    { kind: typeof HEADLESS_LAYOUT_GAPS.unpaginatedStory }
  >["story"],
  HeadlessLayoutGap
>;

const readPaintFeatures = (document: Document): DocumentPaintFeatures => ({
  pageBorders: (document.package.document.sections ?? []).some((section) =>
    Object.values(section.properties.pageBorders ?? {}).some(
      (border) => border !== undefined,
    ),
  ),
  watermark: getDocumentWatermark(document) !== undefined,
});

type BuildFlowOptionsArgs = {
  readonly document: Document;
  readonly pageContentHeight: number;
  readonly bodyFlowSettings: DocumentLayoutSettings["bodyFlowOptions"];
};

const buildFlowOptions = ({
  document,
  pageContentHeight,
  bodyFlowSettings,
}: BuildFlowOptionsArgs): ToFlowBlocksOptions => {
  const documentFontFacts = buildDocumentFontFacts(document.package.fontTable);
  const options: ToFlowBlocksOptions = {
    ...bodyFlowSettings,
    pageContentHeight,
    mathPresentation: "plain-text",
    defaultSize: WORD_UNSPECIFIED_FONT_SIZE,
    fontAlternates: buildFontAlternates(document.package.fontTable),
    ...(documentFontFacts === undefined ? {} : { documentFontFacts }),
    ...(document.package.styles ? { styles: document.package.styles } : {}),
  };
  const theme = document.package.theme;
  if (theme) {
    options.theme = theme;
  }
  const finalSectionDocumentGridLinePitchTwips = resolveDocumentGridLinePitch(
    document.package.document.sections?.at(-1)?.properties.docGrid,
  );
  if (finalSectionDocumentGridLinePitchTwips !== undefined) {
    options.finalSectionDocumentGridLinePitchTwips =
      finalSectionDocumentGridLinePitchTwips;
  }
  return options;
};

const readsMirrorMargins = (
  settings: Document["package"]["settings"],
): boolean => settings?.mirrorMargins === true;

const buildBlockLookup = (
  blocks: readonly FlowBlock[],
  measures: readonly Measure[],
): BlockLookup =>
  new Map(
    blocks.flatMap((block, index) => {
      const measure = measures.at(index);
      return measure === undefined
        ? []
        : [[String(block.id), { block, measure }] as const];
    }),
  );

/**
 * What every non-body story is converted with: the same styles, theme, font
 * alternates, tab grid and line-breaking rules the body was flattened with.
 * Derived from the body's own options rather than re-read from settings, so a
 * header cannot come to break lines differently from the paragraph above it.
 */
type StoryOptions = Omit<ConvertFootnoteOptions, "measureBlocks">;

const buildStoryOptions = (
  flowOptions: ToFlowBlocksOptions,
  storyFlowSettings: DocumentLayoutSettings["storyFlowOptions"],
): StoryOptions => ({
  ...storyFlowSettings,
  ...(flowOptions.mathPresentation === undefined
    ? {}
    : { mathPresentation: flowOptions.mathPresentation }),
  ...(flowOptions.documentFontFacts === undefined
    ? {}
    : { documentFontFacts: flowOptions.documentFontFacts }),
  ...(flowOptions.embeddedFontFamilyMap === undefined
    ? {}
    : { embeddedFontFamilyMap: flowOptions.embeddedFontFamilyMap }),
  ...(flowOptions.defaultSize === undefined
    ? {}
    : { defaultSize: flowOptions.defaultSize }),
  ...(flowOptions.styles === undefined ? {} : { styles: flowOptions.styles }),
  ...(flowOptions.theme === undefined ? {} : { theme: flowOptions.theme }),
  ...(flowOptions.fontAlternates === undefined
    ? {}
    : { fontAlternates: flowOptions.fontAlternates }),
});

/** Most layout passes a document takes while its stories and fields settle. */
const MAX_LAYOUT_PASSES = 3;

/** How a pass measures the fields of every story. */
type StoryFields = {
  /**
   * The page count page-number fields are measured at. A header is measured
   * once and painted on every page, so `PAGE` reserves the width of the largest
   * number rather than of the page it happens to be measured for.
   */
  readonly pageCount: number;
  readonly clock: FieldClock;
  /** What the stories' fields read off the laid-out body; absent until then. */
  readonly inputs?: StoryFieldInputs;
  /** The body's fields as the previous pass evaluated them; absent at first. */
  readonly bodyFields?: FieldTextValues;
  /** What the notes' fields read off the previous pass; absent at first. */
  readonly notes?: NoteFieldInputs;
};

type ConvertStoriesOptions = Omit<StoryFields, "bodyFields" | "notes"> & {
  readonly parts: ReadonlyMap<string, HeaderFooter> | undefined;
  readonly contentWidth: number;
  readonly metrics: HeaderFooterMetrics;
  readonly storyOptions: StoryOptions;
};

type HeadlessStories = {
  readonly headerContentByRId: ReadonlyMap<string, HeaderFooterContent>;
  readonly footerContentByRId: ReadonlyMap<string, HeaderFooterContent>;
};

/** Whether two conversions of the same parts leave the body where it is. */
const storiesPushBodyAlike = (
  before: ReadonlyMap<string, HeaderFooterContent>,
  after: ReadonlyMap<string, HeaderFooterContent>,
): boolean =>
  before.size === after.size &&
  [...before].every(([rId, content]) => {
    const next = after.get(rId);
    return next !== undefined && pushesBodyAlike(content, next);
  });

const convertStories = ({
  parts,
  contentWidth,
  metrics,
  storyOptions,
  pageCount,
  clock,
  inputs,
}: ConvertStoriesOptions): ReadonlyMap<string, HeaderFooterContent> => {
  const contentByRId = new Map<string, HeaderFooterContent>();
  for (const [rId, part] of parts ?? []) {
    const content = convertHeaderFooterToContent(part, contentWidth, metrics, {
      ...storyOptions,
      resolveFields: (blocks) =>
        buildStoryFieldValues({
          blocks,
          pageCount,
          clock,
          ...(inputs === undefined ? {} : { inputs }),
        }),
      measureBlocks: (blocks, width, fieldValues) =>
        measureBlocks(blocks, width, fieldValues, undefined, undefined, {
          allowEndTabOverflow: true,
        }),
      rId,
    });
    if (content) {
      contentByRId.set(rId, content);
    }
  }
  return contentByRId;
};

/**
 * The header and footer parts whose author left them without a paragraph. A
 * part that could not be read as one has no content either, and keeps no
 * source: it is not empty but missing.
 */
const collectEmptyParts = ({
  headers,
  footers,
}: Document["package"]): ReadonlySet<string> =>
  new Set(
    [...(headers ?? []), ...(footers ?? [])]
      .filter(
        ([, { content, verbatimXml }]) =>
          content.length === 0 && verbatimXml !== undefined,
      )
      .map(([rId]) => rId),
  );

/**
 * Watermarks by the header part that carries them. Word puts the shape in a
 * header, so a document with `w:titlePg` or even/odd headers can carry a
 * different watermark per page; the per-rId map is what lets the builder pick
 * the right one instead of painting one header's watermark behind every page.
 */
const collectWatermarks = (
  headers: ReadonlyMap<string, HeaderFooter> | undefined,
): ReadonlyMap<string, Watermark> => {
  const byRId = new Map<string, Watermark>();
  for (const [rId, header] of headers ?? []) {
    if (header.watermark) {
      byRId.set(rId, header.watermark);
    }
  }
  return byRId;
};

/**
 * A picture watermark's bytes, as a `data:` URL.
 *
 * Resolved through `imageTarget`, the package path the relationship pointed at
 * when the watermark was parsed: relationship ids are scoped per header part
 * and repeat across parts, so the path is the only unambiguous handle. A linked
 * (external) image resolves to nothing, and the builder reports it.
 */
const resolveWatermarkImageSrc = (
  document: Document,
  watermark: Watermark | undefined,
): string | undefined => {
  if (watermark?.kind !== "picture" || watermark.imageTargetExternal === true) {
    return undefined;
  }
  const target = watermark.imageTarget;
  return target === undefined
    ? undefined
    : document.package.media?.get(target)?.dataUrl;
};

/**
 * The scope every extracted face's family carries here.
 *
 * `getEmbeddedFontFaces` defaults it to a fresh random id, which would make two
 * layouts of one package differ in a field the caller compares. Deriving it
 * from the package's own bytes keeps two layouts of one package identical
 * while keeping two *different* packages apart: a DOM backend registers each
 * face under this name, so a fixed scope would let two documents on one page
 * define competing faces under one name and leave which one wins to font
 * matching.
 */
const embeddedFontNonce = (source: ArrayBuffer): string =>
  createHash("sha256")
    .update(new Uint8Array(source))
    .digest("hex")
    .slice(0, NONCE_LENGTH);

/** Enough of the digest to separate packages without bloating every family. */
const NONCE_LENGTH = 12;

/** Whether `fontTable.xml` declares any embedded face at all. */
const declaresEmbeddedFonts = (document: Document): boolean =>
  (document.package.fontTable?.fonts ?? []).some(
    (font) =>
      font.embedRegular !== undefined ||
      font.embedBold !== undefined ||
      font.embedItalic !== undefined ||
      font.embedBoldItalic !== undefined,
  );

type PackageRecordEntries = readonly (readonly [string, unknown])[];

/**
 * Whether `test` holds for any record in the package's content model.
 *
 * Every story a page paints, body, headers, footers and notes alike, is built
 * from the same content model, so one walk over the package answers for all of
 * them. Headers and footers are keyed by relationship id in `Map`s, which
 * `Object.entries` sees as empty, so the walk descends into map values too.
 */
const somePackageRecord = (
  value: unknown,
  test: (entries: PackageRecordEntries) => boolean,
): boolean => {
  if (Array.isArray(value) || value instanceof Map) {
    for (const child of value.values()) {
      if (somePackageRecord(child, test)) {
        return true;
      }
    }
    return false;
  }
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const entries = Object.entries(value);
  return (
    test(entries) || entries.some(([, child]) => somePackageRecord(child, test))
  );
};

/** Number formats (§17.18.59) that count in Hebrew or Arabic letters. */
const RIGHT_TO_LEFT_NUMBER_FORMATS: ReadonlySet<string> = new Set([
  "hebrew1",
  "hebrew2",
  "arabicAlpha",
  "arabicAbjad",
] as const satisfies readonly NumberFormat[]);

/**
 * Whether any text in the package needs shaping. The answer decides whether
 * the shaper is fetched at all: a document in Latin, Cyrillic or Greek must not
 * pay for an artifact it has no use for.
 */
const packageNeedsShaping = (value: unknown): boolean =>
  somePackageRecord(value, (entries) => {
    // Stated right-to-left content is ordered by the same artifact, even when
    // it holds nothing but digits and Latin.
    const statesRightToLeft = entries.some(
      ([key, child]) =>
        ((key === "bidi" || key === "rtl") && child === true) ||
        (key === "direction" && child === "rtl") ||
        (key === "numFmt" &&
          typeof child === "string" &&
          RIGHT_TO_LEFT_NUMBER_FORMATS.has(child)) ||
        (key === "lvlText" &&
          typeof child === "string" &&
          ordersRightToLeft(child)),
    );
    if (statesRightToLeft) {
      return true;
    }
    const text = entries.find(([key]) => key === "text")?.[1];
    const kind = entries.find(([key]) => key === "type")?.[1];
    return (
      kind === "text" &&
      typeof text === "string" &&
      (needsShaping(text) || ordersRightToLeft(text))
    );
  });

/**
 * Parse and paginate a package. Fails rather than defaulting when no
 * measurement backend is installed: a layout measured by the wrong provider
 * is wrong in a way no downstream check catches.
 */
export const layoutDocxHeadless = async (
  input: DocxInput,
  options: HeadlessLayoutOptions = {},
): Promise<Result<HeadlessLayoutResult, HeadlessLayoutError>> => {
  const providerCheck = Result.try(() =>
    getMeasureProvider().getFontMetrics({ fontSize: 11 }),
  );
  if (providerCheck.isErr()) {
    return Result.err(
      new HeadlessLayoutError({
        message:
          "No MeasureProvider is installed. Install one (installHeadlessMeasureProvider on a " +
          "server, installCanvasMeasureProvider in a browser) before laying out.",
        cause: providerCheck.error,
      }),
    );
  }

  const parsed = await Result.tryPromise({
    try: () => parseDocx(input, { preloadFonts: false }),
    catch: (cause) =>
      new HeadlessLayoutError({
        message: "The package could not be parsed.",
        cause,
      }),
  });
  if (parsed.isErr()) {
    return Result.err(parsed.error);
  }
  const document = parsed.value;

  // The document was parsed here, so its warning list is this call's to extend:
  // a projection approximation is one more thing folio did to open the package,
  // and it belongs beside the parse boundary's own normalisations.
  const { context: projectionContext, warnings: projectionWarnings } =
    createParseWarningCollector("word/document.xml");
  const projected = Result.try(() =>
    toProseDoc(document, {
      ...(document.package.styles ? { styles: document.package.styles } : {}),
      ...(document.package.theme ? { theme: document.package.theme } : {}),
      warn: projectionContext.warn,
    }),
  );
  if (projected.isErr()) {
    return Result.err(
      new HeadlessLayoutError({
        message: "The document could not be projected to the editable model.",
        cause: projected.error,
      }),
    );
  }
  const recorded = projectionWarnings();
  if (recorded.length > 0) {
    document.parseWarnings = [...(document.parseWarnings ?? []), ...recorded];
    document.warnings = [
      ...(document.warnings ?? []),
      ...formatParseWarnings(recorded),
    ];
  }

  // Before anything is measured, and only for a document that contains a run
  // whose glyphs shaping has to choose: the measure seam is synchronous, so a
  // measurement cannot fetch anything of its own.
  if (packageNeedsShaping(document.package)) {
    const loaded = await Result.tryPromise({
      try: () => getShaper(),
      catch: (cause) =>
        new HeadlessLayoutError({
          message:
            "The text shaper could not be loaded, and this document needs one.",
          cause,
        }),
    });
    if (loaded.isErr()) {
      return Result.err(loaded.error);
    }
  }

  const sections = document.package.document.sections ?? [];
  const sectionProperties = sections.map(({ properties }) => properties);
  const firstSection = sections.at(0)?.properties;
  const finalSection = sections.at(-1)?.properties ?? firstSection;
  const pageSize = getPageSize(firstSection);
  const margins = getMargins(firstSection, document.package.settings);
  const contentWidth = pageSize.w - margins.left - margins.right;
  const pageContentHeight = pageSize.h - margins.top - margins.bottom;

  const endnotePosition = resolveEndnotePosition(
    document.package.settings?.endnotePr?.position,
    finalSection,
  );
  const documentLayoutSettings = resolveDocumentLayoutSettings(
    document.package.settings,
  );
  const flowOptions = buildFlowOptions({
    document,
    pageContentHeight,
    bodyFlowSettings: documentLayoutSettings.bodyFlowOptions,
  });
  const bodyTrailingEndnoteIds = trailingEndnoteIds(
    document.package.endnotes,
    endnotePosition,
  );
  if (bodyTrailingEndnoteIds.size > 0) {
    flowOptions.trailingEndnoteIds = bodyTrailingEndnoteIds;
  }
  const storyOptions: StoryOptions = {
    ...buildStoryOptions(flowOptions, documentLayoutSettings.storyFlowOptions),
    ...(document.package.numbering === undefined
      ? {}
      : { numbering: document.package.numbering }),
  };

  const convertHeadersAndFooters = (fields: StoryFields): HeadlessStories => {
    const shared = { contentWidth, storyOptions, ...fields } as const;
    return {
      headerContentByRId: convertStories({
        ...shared,
        parts: document.package.headers,
        metrics: { section: "header", pageSize, margins },
      }),
      footerContentByRId: convertStories({
        ...shared,
        parts: document.package.footers,
        metrics: { section: "footer", pageSize, margins },
      }),
    };
  };

  // One synchronous pass over every story: the body, its notes, then headers
  // and footers.
  const layOutOnce = (estimate: StoryFields) => {
    // A note's fields are evaluated for the page the previous pass put it on,
    // which only the laid-out body confirms: kept to check against it.
    const noteStories: NoteStoryFields[] = [];
    const noteInputs =
      estimate.notes ??
      unplacedNoteFieldInputs(estimate.pageCount, estimate.clock);
    const noteOptions = {
      ...storyOptions,
      measureBlocks: (
        blocks: ResolvedFlowBlock[],
        width: number,
        fieldValues: FieldTextValues,
      ) => measureBlocks(blocks, width, fieldValues),
      resolveFields: (
        blocks: readonly FlowBlock[],
        note: NoteStoryKey | undefined,
      ) => {
        const values = resolveNoteFieldValues(blocks, note, noteInputs);
        noteStories.push({ blocks, note, values });
        return values;
      },
    };
    const laidOut = Result.try(() => {
      const authored = toFlowBlocks(projected.value, flowOptions);

      // Body markers carry the raw `w:id` as their text; Word paints the
      // reference-order number. Remapping before measurement is what keeps the
      // marker's measured width, the painted digits and the number on the body in
      // the footnote band all the same number.
      const footnotes = document.package.footnotes ?? [];
      const endnotes = document.package.endnotes ?? [];
      const footnoteRefs = collectFootnoteRefs(authored);
      const footnoteLabels = resolveNoteLabels({
        kind: "footnote",
        blocks: authored,
        notes: footnotes,
        sections: sectionProperties,
      });
      const endnoteLabels = resolveNoteLabels({
        kind: "endnote",
        blocks: authored,
        notes: endnotes,
        sections: sectionProperties,
      });
      const numbered = remapNoteMarkerText(authored, {
        footnotes: footnoteLabels,
        endnotes: endnoteLabels,
      });
      const sectionHeaderFooterRefs = resolveSectionHeaderFooterRefs(document);
      const estimatedStories = convertHeadersAndFooters(estimate);
      const firstRefs = sectionHeaderFooterRefs?.at(0);
      const pageGeometry = resolveBodyPageGeometry({
        blocks: numbered,
        pageSize,
        margins,
        columns: getColumns(firstSection),
        pageNumbering: getPageNumbering(firstSection),
        sections: sectionProperties,
        finalSection,
        settings: document.package.settings,
        sectionHeaderFooterRefs,
        header: firstRefs?.headerDefault
          ? estimatedStories.headerContentByRId.get(firstRefs.headerDefault)
          : undefined,
        footer: firstRefs?.footerDefault
          ? estimatedStories.footerContentByRId.get(firstRefs.footerDefault)
          : undefined,
        ...estimatedStories,
      });
      const { blocks } = pageGeometry;
      const measures = pageGeometry.measure(
        blocks,
        estimate.bodyFields ?? NO_FIELD_VALUES,
      );

      const footnoteContentById =
        footnoteRefs.length === 0
          ? undefined
          : buildFootnoteContentMap(
              footnotes,
              footnoteLabels,
              contentWidth,
              noteOptions,
            );
      const measureSeparator = (story: Footnote | undefined) =>
        footnoteContentById === undefined
          ? undefined
          : measureFootnoteSeparatorBand(story, contentWidth, noteOptions);
      const footnoteSeparator = measureSeparator(
        document.package.footnoteSeparator,
      );
      const footnoteContinuationSeparator = measureSeparator(
        document.package.footnoteContinuationSeparator,
      );
      // The paginator reserves each note's band on the page its reference line
      // lands on, so it needs the heights before it places a line. The separator
      // slot is added once per note-bearing page by the paginator itself.
      const footnoteHeightById = new Map<number, number>();
      for (const [id, content] of footnoteContentById ?? []) {
        footnoteHeightById.set(
          id,
          content.height + FOOTNOTE_ENTRY_MARGIN_BOTTOM,
        );
      }

      // Endnotes paginate with the body, after its last block (or each
      // section's, for `w:pos="sectEnd"`).
      const endnoteAreas = prepareEndnoteAreas({
        blocks,
        endnotes,
        labels: endnoteLabels,
        position: endnotePosition,
        sections: sectionProperties,
        gutterSettings: document.package.settings,
        separatorStories: {
          separator: document.package.endnoteSeparator,
          continuationSeparator: document.package.endnoteContinuationSeparator,
        },
        options: noteOptions,
      });
      const layoutOptions: LayoutOptions = {
        ...pageGeometry.layoutOptions,
        ...documentLayoutSettings.layoutOptions,
        sectionVerticalAlignments: sections.map(
          ({ properties }) => properties.verticalAlign,
        ),
        pageGap: options.pageGap ?? 0,
        titlePage: firstSection?.titlePg === true,
        evenAndOddHeaders:
          document.package.settings?.evenAndOddHeaders === true,
        mirrorMargins: readsMirrorMargins(document.package.settings),
        // A note that does not fit below its reference continues on the next
        // page, as in the editor.
        ...(footnoteHeightById.size === 0 || footnoteContentById === undefined
          ? {}
          : {
              ...(footnoteSeparator === undefined ? {} : { footnoteSeparator }),
              footnoteHeightById,
              footnoteHeadHeightById: footnoteHeadHeights(
                footnoteContentById,
                footnoteHeightById,
              ),
              footnoteContinuation: { trailingPages: 0 },
            }),
        ...(endnoteAreas === undefined
          ? {}
          : { noteAreas: endnoteAreas.noteAreas }),
      };
      const settled = settleBodyFloatingWrap({
        blocks,
        measures,
        layout: (bodyMeasures) => {
          const flow = spliceEndnoteAreas(blocks, bodyMeasures, endnoteAreas);
          return layoutResolvedDocument(
            flow.blocks,
            flow.measures,
            layoutOptions,
          );
        },
        measure: (inputs) =>
          pageGeometry.measure(
            blocks,
            estimate.bodyFields ?? NO_FIELD_VALUES,
            inputs,
          ),
      });
      const flow = spliceEndnoteAreas(blocks, settled.measures, endnoteAreas);
      const paginated =
        layoutOptions.footnoteContinuation === undefined ||
        footnoteContentById === undefined
          ? settled.layout
          : settleFootnoteContinuation({
              layout: settled.layout,
              contentById: footnoteContentById,
              continuationSeparator: footnoteContinuationSeparator,
              used: { carriedHeights: undefined, trailingPages: 0 },
              relayout: (carriedHeights, trailingPages) =>
                layoutResolvedDocument(flow.blocks, flow.measures, {
                  ...layoutOptions,
                  ...(carriedHeights === undefined
                    ? {}
                    : { footnoteCarriedHeights: carriedHeights }),
                  footnoteContinuation: { trailingPages },
                }),
            }).layout;
      const blockLookup = buildBlockLookup(flow.blocks, flow.measures);
      for (const [blockId, noteStory] of endnoteAreas?.noteStoryByBlockId ??
        []) {
        const entry = blockLookup.get(blockId);
        if (entry !== undefined) {
          entry.noteStory = noteStory;
        }
      }
      const continuationSeparator =
        endnoteAreas?.noteAreas.continuationSeparator;
      if (continuationSeparator !== undefined) {
        blockLookup.set(
          String(continuationSeparator.block.id),
          continuationSeparator,
        );
      }
      return {
        layout: attachAuthoredMarginsToLayoutPages(paginated, {
          authoredMargins: margins,
          mirrorMargins: readsMirrorMargins(document.package.settings),
          sectionPropertiesForMargins: sectionProperties,
          gutterSettings: document.package.settings,
        }),
        blockLookup,
        footnoteContentById,
        blocks,
        bodyMeasures: settled.measures,
        estimatedStories,
      };
    });
    if (laidOut.isErr()) {
      return Result.err(
        new HeadlessLayoutError({
          message: "The document could not be paginated.",
          cause: laidOut.error,
        }),
      );
    }

    const {
      layout,
      blockLookup,
      footnoteContentById,
      blocks,
      bodyMeasures,
      estimatedStories,
    } = laidOut.value;

    // Converted again now that a page-number field has the final page count to
    // measure against, and the body's fields evaluated against the pages they
    // landed on.
    const stories = Result.try(() => {
      const pageCount = layout.pages.length;
      const { clock } = estimate;
      const styleReferences: { value?: RunningStyleReferences } = {};
      const getRunningStyleReferences = () =>
        (styleReferences.value ??= collectRunningStyleReferences({
          pages: layout.pages,
          blocks,
          styles: document.package.styles,
        }));
      const seqValues = buildSeqValues(blocks);
      const places = createFlowPlaces({
        blocks,
        measures: bodyMeasures,
        pages: layout.pages,
      });
      const inputs: StoryFieldInputs = {
        bookmarkPages: buildBookmarkPageMap(places),
        bookmarkText: buildBookmarkText(
          blocks,
          bookmarkRanges(projected.value),
          estimate.bodyFields === undefined
            ? { seqValues }
            : { fieldValues: estimate.bodyFields, seqValues },
        ),
        seqValues,
        sectionPageCounts: buildSectionPageCounts(layout.pages),
        getRunningStyleReferences,
      };
      const shared: SharedFieldInputs = {
        ...inputs,
        totalPages: pageCount,
        clock,
      };
      const body = resolveFieldValues({
        places,
        shared,
      });
      const notes: NoteFieldInputs = {
        places: buildNotePlaces(
          layout.pages,
          (blockId) => blockLookup.get(String(blockId))?.noteStory,
        ),
        shared,
      };
      const fields: StoryFields = {
        pageCount,
        clock,
        inputs,
        bodyFields: body.values,
        notes,
      };
      const { headerContentByRId, footerContentByRId } =
        convertHeadersAndFooters(fields);
      return {
        fields,
        settled:
          storiesPushBodyAlike(
            estimatedStories.headerContentByRId,
            headerContentByRId,
          ) &&
          storiesPushBodyAlike(
            estimatedStories.footerContentByRId,
            footerContentByRId,
          ) &&
          (estimate.bodyFields === undefined
            ? !body.changed
            : fieldValuesEqual(estimate.bodyFields, body.values)) &&
          noteFieldsSettled(noteStories, notes),
        headerContentByRId,
        footerContentByRId,
        runningStyleReferences: styleReferences.value,
        unplacedFields: body.unplaced,
      };
    });
    if (stories.isErr()) {
      return Result.err(
        new HeadlessLayoutError({
          message: "The header and footer stories could not be laid out.",
          cause: stories.error,
        }),
      );
    }
    return Result.ok({
      layout,
      blockLookup,
      footnoteContentById,
      ...stories.value,
    });
  };

  // A header's height moves the body, while its page count and style references
  // are read off the laid-out body; a body or note field's value is read off the
  // page it lands on, and its width can move what follows. While a pass changes
  // either, the body is laid out again around the stories and fields as they
  // will be drawn. Page numbers depend on the layout they help produce, so the
  // layouts are capped. A body or note field paints the text it was measured
  // at, and a header or footer is measured against the layout's own pages, so
  // the last layout paints what it measured even when it has not settled. That
  // is reported: a page number in it may name the page of the layout before.
  const layOut = () => {
    let laidOut = layOutOnce({
      pageCount: 1,
      clock: options.clock ?? DEFAULT_FIELD_CLOCK,
    });
    let layouts = 1;
    while (
      layouts < MAX_LAYOUT_PASSES &&
      laidOut.isOk() &&
      !laidOut.value.settled
    ) {
      laidOut = layOutOnce(laidOut.value.fields);
      layouts += 1;
    }
    return laidOut.isErr()
      ? Result.err(laidOut.error)
      : Result.ok({ ...laidOut.value, layouts });
  };

  // Measurement hyphenates synchronously and cannot wait for a dictionary, so
  // a pass that lacked one loads exactly those it asked for and lays out again.
  // A document without automatic hyphenation, or whose dictionaries are
  // already loaded, lays out once.
  let pass = collectRequestedHyphenationDictionaries(layOut);
  if (pass.missing.size > 0) {
    const loaded = await preloadHyphenationDictionaries(pass.missing);
    if (loaded.isErr()) {
      return Result.err(
        new HeadlessLayoutError({
          message:
            "A hyphenation dictionary could not be loaded, and this document needs one.",
          cause: loaded.error,
        }),
      );
    }
    pass = collectRequestedHyphenationDictionaries(layOut);
  }
  if (pass.result.isErr()) {
    return Result.err(pass.result.error);
  }
  const {
    layout,
    blockLookup,
    footnoteContentById,
    runningStyleReferences,
    headerContentByRId,
    footerContentByRId,
    settled,
    layouts,
    unplacedFields,
  } = pass.result.value;
  const unsettled: HeadlessLayoutGap[] = settled
    ? []
    : [
        {
          kind: HEADLESS_LAYOUT_GAPS.unsettledFields,
          layouts,
          detail: `fields or header and footer heights still moved after ${String(layouts)} layouts, so a page number may name the page it was on in the layout before`,
        },
      ];
  const unplaced: HeadlessLayoutGap[] = unplacedFields.map(
    ({ pmStart, detail }) => ({
      kind: HEADLESS_LAYOUT_GAPS.unplacedField,
      pmStart,
      detail,
    }),
  );

  const embeddedFonts = declaresEmbeddedFonts(document)
    ? await Result.tryPromise({
        try: async () => {
          const source = await toArrayBuffer(input);
          return extractEmbeddedFonts(source, embeddedFontNonce(source));
        },
        catch: (cause) =>
          new HeadlessLayoutError({
            message: "The package's embedded fonts could not be extracted.",
            cause,
          }),
      })
    : Result.ok<EmbeddedFont[], HeadlessLayoutError>([]);
  if (embeddedFonts.isErr()) {
    return Result.err(embeddedFonts.error);
  }

  const watermark = getDocumentWatermark(document);
  // `watermarkImageSrc` is one source for the whole document, so a package with
  // a different picture per header (a `w:titlePg` first page, or even/odd
  // headers) cannot be served by it: supplying it anyway would paint one
  // header's picture under another's watermark, silently. It is supplied only
  // when every picture watermark in the package resolves to the same source,
  // and withheld otherwise so the builder reports the picture it could not
  // paint. Serving them properly needs a source per relationship id.
  const watermarksByHeader = collectWatermarks(document.package.headers);
  const pictureSources = new Set(
    [watermark, ...watermarksByHeader.values()]
      .filter((candidate) => candidate !== undefined)
      .map((candidate) => resolveWatermarkImageSrc(document, candidate)),
  );
  const watermarkImageSrc =
    pictureSources.size === 1 ? [...pictureSources].at(0) : undefined;
  const pageBorders = firstSection?.pageBorders;

  return Result.ok({
    layout,
    blockLookup,
    document,
    proseDoc: projected.value,
    documentFeatures: readPaintFeatures(document),
    furniture: {
      ...(flowOptions.documentFontFacts === undefined
        ? {}
        : { documentFontFacts: flowOptions.documentFontFacts }),
      // The painter takes one page-border spec and one theme per render, so the
      // first section's borders are the document's borders here too.
      ...(pageBorders === undefined ? {} : { pageBorders }),
      ...(document.package.theme === undefined
        ? {}
        : { theme: document.package.theme }),
      ...(watermark === undefined ? {} : { watermark }),
      watermarkByHeaderRId: watermarksByHeader,
      ...(watermarkImageSrc === undefined ? {} : { watermarkImageSrc }),
      headerContentByRId,
      footerContentByRId,
      emptyHeaderFooterRIds: collectEmptyParts(document.package),
      ...(runningStyleReferences === undefined
        ? {}
        : { runningStyleReferences }),
      titlePg: firstSection?.titlePg === true,
      ...(footnoteContentById === undefined
        ? {}
        : {
            footnoteContentById: footnoteContentById satisfies ReadonlyMap<
              number,
              FootnoteContent
            >,
          }),
    },
    embeddedFonts: embeddedFonts.value,
    unsupported: [
      ...Object.values<HeadlessLayoutGap>(UNPAGINATED_STORIES),
      ...unsettled,
      ...unplaced,
    ],
  });
};
