/**
 * `Layout` + `BlockLookup` → `DisplayList`.
 *
 * The single source of truth for painting. Two backends consume the result and
 * neither may look behind it, so anything missing here is painted nowhere.
 *
 * Purity is a hard requirement, not a preference: no clock, no randomness, no
 * `globalThis.document`. The font and image tables intern in first-use page
 * order, and author colours are assigned per build, so two builds of one layout
 * are deeply equal. The one impure edge is the measure provider, which the
 * composition root installs and which is deterministic for a given font set;
 * that is the same seam line breaking already ran through, which is the point.
 */

import { headingLevelOf } from "@stll/docx-core/model";

import { layoutPageFieldContext } from "../../fields/paintedFieldText";
import { buildSectionPageCounts } from "../../fields/sectionPageCounts";
import type { EmbeddedFont } from "../../fonts/embeddedFonts";
import type {
  Fragment,
  ImageRun,
  Layout,
  Page,
  ParagraphBlock,
} from "../../layout-engine/types";
import type { BlockLookup, BlockLookupEntry } from "../../layout-painter/index";
import {
  PAGE_LAYERS_OVER_BODY,
  PAGE_LAYERS_UNDER_BODY,
  type PagePaintLayer,
} from "../../layout-painter/pagePaintLayers";
import { adjacentParagraphNeighbor } from "../../utils/paragraphGrouping";
import {
  pageHorizontalColumns,
  paragraphInlinePictureViewport,
} from "../../utils/paragraphInlineLayout";
import type { HorizontalClipViewport } from "../../utils/paragraphInlineLayout";
import { HIT_REGION_KINDS } from "../primitives";
import type {
  DisplayColor,
  DisplayCommentAnnotation,
  DisplayHitRegionKind,
  DisplayImageRef,
  DisplayLink,
  DisplayLinkTarget,
  DisplayList,
  DisplayMetadata,
  DisplayOutlineEntry,
  DisplayPage,
  DisplayRect,
  DisplayStoryRef,
} from "../types";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import { AuthorColorTable, type BuildContext } from "./buildContext";
import { DOC_CANVAS } from "./colors";
import type { DisplayCommentInput } from "./commentAnnotations";
import {
  collectFloatingImages,
  type FloatingImagePlacement,
  pageGeometryOf,
} from "./floatingImages";
import { FontTable } from "./fontTable";
import { type PageFurnitureInputs, paintPageFurniture } from "./furniture";
import {
  ImageTable,
  paintImageFragment,
  type TiffReader,
} from "./imagePrimitives";
import {
  paintColumnSeparators,
  paintFlowedNoteSeparators,
  paintPageBackground,
} from "./pageFurniture";
import { paintParagraphFragment } from "./paragraphPrimitives";
import {
  blockRegion,
  createPageComposer,
  type DeferredPaint,
  type PageComposer,
  paintOverBehindText,
} from "./regions";
import { tableFragmentPaint, type TableRowsPaint } from "./tablePrimitives";
import { paintTextBoxFragment } from "./textBoxPrimitives";
import { UnsupportedCollector, unsupportedItem } from "./unsupported";
import type { VectorPictureReader } from "./vectorPicture";

/** A document-wide gap is attributed to the first page, the only one certain to exist. */
const FIRST_PAGE_INDEX = 0;

/**
 * Every feature a source document can have that a `Layout` does not record and
 * that nothing on a page betrays, with the reason it paints nothing when the
 * caller supplies neither the construct nor a flag denying it. The list is the
 * single source of truth: {@link DocumentFeatures} is derived from it, so a
 * feature added here cannot be left without a flag or without a reason.
 *
 * Footnote bodies and header/footer stories are deliberately absent: a page
 * that carries them says so itself (`footnoteIds`, `headerFooterRefs`), so
 * their gaps are reported per page from the layout rather than from a
 * document-wide flag the caller would have to remember to set.
 */
const DOCUMENT_FEATURE_GAPS: readonly [
  readonly [
    "pageBorders",
    "w:pgBorders reach the painter through render options, not through Layout, and none were supplied to the builder",
  ],
  readonly [
    "watermark",
    "watermarks reach the painter through render options, not through Layout, and none was supplied to the builder",
  ],
] = [
  [
    "pageBorders",
    "w:pgBorders reach the painter through render options, not through Layout, and none were supplied to the builder",
  ],
  [
    "watermark",
    "watermarks reach the painter through render options, not through Layout, and none was supplied to the builder",
  ],
] as const satisfies readonly (readonly [
  keyof typeof UNSUPPORTED_CONSTRUCT,
  string,
])[];

/**
 * Which of those features the source document actually has. The builder cannot
 * detect them, so the caller that parsed the document states it.
 */
export type DocumentFeatures = {
  readonly [Feature in (typeof DOCUMENT_FEATURE_GAPS)[number][0]]: boolean;
};

export type BuildDisplayListOptions = PageFurnitureInputs & {
  /** Rotate printable cell text only where the consumer needs no caret regions. */
  readonly cellTextMode?: BuildContext["cellTextMode"];
  /** Editors need the full text for hit testing. PDF search sees even clipped glyphs. */
  readonly splitRowText?: "complete" | "visible";
  /** Editors need the full footnote for hit testing. PDF search sees even clipped glyphs. */
  readonly splitFootnoteText?: "complete" | "visible";
  readonly layout: Layout;
  readonly blockLookup: BlockLookup;
  readonly metadata?: DisplayMetadata;
  /** Page background. Defaults to opaque white: the PDF has no theme. */
  readonly pageBackground?: DisplayColor;
  /**
   * States, for each construct in {@link DOCUMENT_FEATURE_GAPS}, whether the
   * document has one at all. Omitted means unknown, and an unknown document is
   * reported as having both: a silent gap is worse than one the reader can
   * dismiss. A construct supplied through {@link PageFurnitureInputs} is
   * painted and never reported, whatever this says.
   */
  readonly documentFeatures?: DocumentFeatures;
  /**
   * The package's own font faces (`fonts/embeddedFonts.ts`). Absent: a face the
   * measurer resolved to an embedded family travels as a name, and a backend
   * that cannot find that name on the host paints the document in a substitute.
   */
  readonly embeddedFonts?: readonly EmbeddedFont[];
  /**
   * Reads SVG pictures into drawing instructions. Supplied for a backend that
   * has no SVG renderer; a browser draws them from their bytes.
   */
  readonly readVectorPicture?: VectorPictureReader;
  /**
   * Converts supported TIFF bytes into PNG bytes for a backend without a
   * browser TIFF decoder. Absent: TIFFs remain reported as unsupported.
   */
  readonly readTiffImage?: TiffReader;
  /** Comment bodies keyed by the `commentIds` already carried on layout runs. */
  readonly comments?: readonly DisplayCommentInput[];
};

const rectKey = ({ xPx, yPx, widthPx, heightPx }: DisplayRect): string =>
  `${String(xPx)}:${String(yPx)}:${String(widthPx)}:${String(heightPx)}`;

const dedupeRects = (rects: readonly DisplayRect[]): readonly DisplayRect[] => {
  const seen = new Set<string>();
  const unique: DisplayRect[] = [];
  for (const rect of rects) {
    const key = rectKey(rect);
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    unique.push(rect);
  }
  return unique;
};

const buildCommentAnnotations = (
  commentsById: Map<number, DisplayCommentInput>,
  commentRects: Map<number, DisplayRect[]>,
): readonly DisplayCommentAnnotation[] => {
  const annotations: DisplayCommentAnnotation[] = [];
  for (const [commentId, rects] of commentRects) {
    const comment = commentsById.get(commentId);
    if (comment === undefined) {
      continue;
    }
    const uniqueRects = dedupeRects(rects);
    if (uniqueRects.length === 0) {
      continue;
    }
    annotations.push({
      commentId,
      rects: uniqueRects,
      contents: comment.contents,
      author: comment.author,
    });
  }
  return annotations;
};

const paragraphTextOf = (block: ParagraphBlock): string =>
  block.runs
    .map((run) => (run.kind === "text" ? run.text : ""))
    .join("")
    .trim();

type FirstPass = {
  readonly bookmarkTargets: ReadonlyMap<string, DisplayLinkTarget>;
  readonly outline: readonly DisplayOutlineEntry[];
};

/**
 * Resolve everything that needs the whole document before any page is painted:
 * where each bookmark lands (a `#name` hyperlink cannot become a page target
 * until then) and the heading outline.
 *
 * The outline takes the levels {@link headingLevelOf} names and no others:
 * `w:outlineLvl` 9 is the reserved body-text value, not a tenth level, and a
 * `TOC Heading` paragraph carrying it would otherwise become a PDF bookmark
 * nested nine deep.
 */
const collectDocumentTargets = (
  layout: Layout,
  blockLookup: BlockLookup,
): FirstPass => {
  const bookmarkTargets = new Map<string, DisplayLinkTarget>();
  const outline: DisplayOutlineEntry[] = [];

  for (const [pageIndex, page] of layout.pages.entries()) {
    for (const fragment of page.fragments) {
      if (fragment.kind !== "paragraph") {
        continue;
      }
      const block = blockLookup.get(String(fragment.blockId))?.block;
      if (block?.kind !== "paragraph") {
        continue;
      }
      for (const name of block.bookmarks ?? []) {
        if (!bookmarkTargets.has(name)) {
          bookmarkTargets.set(name, {
            kind: "page",
            pageIndex,
            yPx: fragment.y,
          });
        }
      }
      const level = headingLevelOf(block.attrs?.outlineLevel);
      if (level !== undefined && fragment.continuesFromPrev !== true) {
        const title = paragraphTextOf(block);
        if (title.length > 0) {
          outline.push({ title, level, pageIndex, yPx: fragment.y });
        }
      }
    }
  }

  return { bookmarkTargets, outline };
};

type PaintFragmentOptions = {
  readonly composer: PageComposer;
  readonly fragment: Fragment;
  readonly entry: BlockLookupEntry;
  readonly context: BuildContext;
  readonly prevFragment: Fragment | undefined;
  readonly prevEntry: BlockLookupEntry | undefined;
  readonly nextFragment: Fragment | undefined;
  readonly nextEntry: BlockLookupEntry | undefined;
  readonly inlinePictureViewport?: HorizontalClipViewport;
  /** A table fragment's paint, and the fills that go down with it. */
  readonly table?: PlacedTablePaint | undefined;
};

type PlacedTablePaint = {
  readonly paint: TableRowsPaint;
  /**
   * The fragments whose fills paint here: this one and those of the same table
   * that follow it, or none when an earlier one painted them.
   */
  readonly fills: readonly TableRowsPaint[];
};

/** Each table fragment's paint, by its place in the page's fragments. */
const placeTablePaints = (
  fragments: readonly Fragment[],
  paints: readonly (TableRowsPaint | undefined)[],
): (PlacedTablePaint | undefined)[] => {
  let opening: TableRowsPaint[] = [];
  return paints.map((paint, index) => {
    if (paint === undefined) {
      return undefined;
    }
    const isContinued =
      paints[index - 1] !== undefined &&
      fragments[index - 1]?.blockId === fragments[index]?.blockId;
    if (isContinued) {
      opening.push(paint);
      return { paint, fills: [] };
    }
    opening = [paint];
    return { paint, fills: opening };
  });
};

const paintFragment = ({
  fragment,
  entry,
  context,
  composer,
  prevFragment,
  prevEntry,
  nextFragment,
  nextEntry,
  inlinePictureViewport,
  table,
}: PaintFragmentOptions): void => {
  const { block, measure } = entry;
  const mismatch = (): void => {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
      pageIndex: context.pageIndex,
      detail: `${fragment.kind} fragment ${String(fragment.blockId)} has a ${block.kind} block and a ${measure.kind} measure`,
      item: unsupportedItem(context, fragment.blockId),
    });
  };

  switch (fragment.kind) {
    case "paragraph": {
      if (block.kind !== "paragraph" || measure.kind !== "paragraph") {
        mismatch();
        return;
      }
      const prevParagraph = adjacentParagraphNeighbor(
        fragment,
        prevFragment,
        prevEntry?.block,
        "prev",
      );
      const nextParagraph = adjacentParagraphNeighbor(
        fragment,
        nextFragment,
        nextEntry?.block,
        "next",
      );
      paintParagraphFragment({
        fragment,
        block,
        measure,
        context,
        composer,
        ...(inlinePictureViewport === undefined
          ? {}
          : { inlinePictureViewport }),
        ...(prevParagraph === undefined ? {} : { prevParagraph }),
        ...(nextParagraph === undefined ? {} : { nextParagraph }),
      });
      return;
    }
    case "table":
      if (table) {
        for (const { paintFills } of table.fills) {
          paintFills(composer);
        }
        table.paint.paintCells(composer);
        return;
      }
      mismatch();
      return;
    case "image":
      if (block.kind === "image") {
        composer.push(paintImageFragment(fragment, block, context));
        return;
      }
      mismatch();
      return;
    case "textBox":
      if (block.kind === "textBox" && measure.kind === "textBox") {
        paintTextBoxFragment({ composer, fragment, block, measure, context });
        return;
      }
      mismatch();
      return;
    default: {
      const unreachable: never = fragment;
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.fragmentKind,
        pageIndex: context.pageIndex,
        detail: `fragment kind ${JSON.stringify(unreachable)} has no builder`,
      });
    }
  }
};

type BuildPageOptions = {
  readonly cellTextMode: NonNullable<BuildContext["cellTextMode"]>;
  readonly splitRowText: NonNullable<BuildDisplayListOptions["splitRowText"]>;
  readonly splitFootnoteText: NonNullable<
    BuildDisplayListOptions["splitFootnoteText"]
  >;
  readonly page: Page;
  readonly pageIndex: number;
  readonly totalPages: number;
  /** Section index -> its page count, for `SECTIONPAGES`. */
  readonly sectionPageCounts: ReadonlyMap<number, number>;
  readonly blockLookup: BlockLookup;
  readonly pageBackground: DisplayColor;
  readonly bookmarkTargets: ReadonlyMap<string, DisplayLinkTarget>;
  readonly fonts: FontTable;
  readonly images: ImageTable;
  readonly unsupported: UnsupportedCollector;
  readonly authorColors: AuthorColorTable;
  readonly furniture: PageFurnitureInputs;
  readonly commentsById: Map<number, DisplayCommentInput>;
};

const paintFloats = (
  composer: PageComposer,
  placements: readonly FloatingImagePlacement[],
): void => {
  for (const { region, primitives } of placements) {
    composer.region(region, () => {
      composer.push(primitives);
    });
  }
};

/**
 * The story of an endnote flowed with the body. It is its own story, as a
 * footnote in the band is: a click on it edits that note.
 */
const flowedNoteStoryOf = (
  entry: BlockLookupEntry | undefined,
): DisplayStoryRef | undefined =>
  entry?.noteStory === undefined
    ? undefined
    : { kind: entry.noteStory.kind, id: entry.noteStory.noteId };

const buildPage = ({
  cellTextMode,
  splitRowText,
  splitFootnoteText,
  page,
  pageIndex,
  totalPages,
  sectionPageCounts,
  blockLookup,
  pageBackground,
  bookmarkTargets,
  fonts,
  images,
  unsupported,
  authorColors,
  furniture,
  commentsById,
}: BuildPageOptions): DisplayPage => {
  const links: DisplayLink[] = [];
  const commentRects = new Map<number, DisplayRect[]>();
  const context: BuildContext = {
    behindText: [],
    cellTextMode,
    splitRowText,
    splitFootnoteText,
    fonts,
    images,
    unsupported,
    authorColors,
    links,
    commentRects,
    bookmarkTargets,
    story: { kind: "body" },
    pageIndex,
    ...layoutPageFieldContext({
      page,
      totalPages,
      sectionPageCounts,
      runningStyleReferences: furniture.runningStyleReferences,
    }),
  };

  const entries = page.fragments.map((fragment) =>
    blockLookup.get(String(fragment.blockId)),
  );

  // Floating images are extracted before anything is painted, because
  // `behindDoc` artwork paints under the body and the rest paints over it: the
  // producer resolves that stacking so no backend has to.
  const geometry = pageGeometryOf(page);
  // A flowed endnote's content belongs to that note's story, as its text does.
  const contextOf = (entry: BlockLookupEntry | undefined): BuildContext => {
    const story = flowedNoteStoryOf(entry);
    return story === undefined ? context : { ...context, story };
  };
  const tablePaints = placeTablePaints(
    page.fragments,
    page.fragments.map((fragment, index) => {
      const entry = entries[index];
      const block = entry?.block;
      const measure = entry?.measure;
      return fragment.kind === "table" &&
        block?.kind === "table" &&
        measure?.kind === "table"
        ? tableFragmentPaint({
            fragment,
            block,
            measure,
            context: contextOf(entry),
            pageGeometry: geometry,
            paintTextBox: paintTextBoxFragment,
          })
        : undefined;
    }),
  );
  const paperPictureViewport = { left: 0, right: page.size.w };
  const pictureColumns = pageHorizontalColumns({
    layout: page.columns,
    contentLeft: page.margins.left,
    contentWidth: page.size.w - page.margins.left - page.margins.right,
  });
  const placedFloats = new Set<ImageRun>();
  const behindFloats: FloatingImagePlacement[] = [];
  const frontFloats: FloatingImagePlacement[] = [];
  for (const [index, fragment] of page.fragments.entries()) {
    const entry = entries[index];
    const block = entry?.block;
    if (fragment.kind !== "paragraph" || block?.kind !== "paragraph") {
      continue;
    }
    for (const placement of collectFloatingImages({
      block,
      fragmentYPx: fragment.y,
      geometry,
      context: contextOf(entry),
      placed: placedFloats,
    })) {
      (placement.behindDoc ? behindFloats : frontFloats).push(placement);
    }
  }

  const pageFurniture = paintPageFurniture({
    page,
    furniture,
    context,
  });

  // The page's layers in the order every page painter follows
  // (`PAGE_PAINT_LAYERS`). The header and footer sit under the whole main
  // document, so a picture anchored in one never covers body text.
  const composer = createPageComposer();
  const paintLayer: Record<
    Exclude<PagePaintLayer, "body">,
    (composer: PageComposer) => void
  > = {
    background: (into) => {
      into.push([paintPageBackground(page, pageBackground)]);
    },
    ...pageFurniture.layers,
  };
  for (const layer of PAGE_LAYERS_UNDER_BODY) {
    paintLayer[layer](composer);
  }

  // The main document, back to front: behind-document floats, text boxes
  // behind the text, the other body fragments in `page.fragments` order,
  // front floats, column separators and the footnote band.
  paintFloats(composer, behindFloats);

  // The body's own box. A click outside it is in a margin, where the caret
  // belongs to whichever line is nearest rather than to the page.
  composer.region(
    {
      kind: HIT_REGION_KINDS.pageContent,
      rect: {
        xPx: page.margins.left,
        yPx: page.margins.top,
        widthPx: page.size.w - page.margins.left - page.margins.right,
        heightPx: page.size.h - page.margins.top - page.margins.bottom,
      },
    },
    () => {
      const paintContent = (content: PageComposer): void => {
        for (const [index, fragment] of page.fragments.entries()) {
          const entry = entries[index];
          if (!entry) {
            unsupported.report({
              construct: UNSUPPORTED_CONSTRUCT.missingBlock,
              pageIndex,
              detail: `no block lookup entry for ${fragment.kind} fragment ${String(fragment.blockId)}`,
              item: unsupportedItem(context, fragment.blockId),
            });
            continue;
          }
          const paintIn = (
            target: PageComposer,
            fragmentContext: BuildContext,
          ): void => {
            const inlinePictureViewport =
              fragment.kind === "paragraph" && entry.block.kind === "paragraph"
                ? paragraphInlinePictureViewport({
                    block: entry.block,
                    fragment,
                    paper: paperPictureViewport,
                    columns: pictureColumns,
                  })
                : undefined;
            target.region(
              blockRegion({
                fragment,
                kind: FRAGMENT_REGION_KIND[fragment.kind],
                context: fragmentContext,
              }),
              () => {
                paintFragment({
                  fragment,
                  entry,
                  context: fragmentContext,
                  table: tablePaints[index],
                  composer: target,
                  prevFragment: page.fragments[index - 1],
                  prevEntry: entries[index - 1],
                  nextFragment: page.fragments[index + 1],
                  nextEntry: entries[index + 1],
                  ...(inlinePictureViewport === undefined
                    ? {}
                    : { inlinePictureViewport }),
                });
              },
            );
          };
          const story = flowedNoteStoryOf(entry);
          const paint: DeferredPaint = (target) => {
            if (story === undefined) {
              paintIn(target, context);
              return;
            }
            target.region(
              {
                kind: HIT_REGION_KINDS.note,
                rect: {
                  xPx: fragment.x,
                  yPx: fragment.y,
                  widthPx: fragment.width,
                  heightPx: fragment.height,
                },
                model: { story },
              },
              () => {
                paintIn(target, { ...context, story });
              },
            );
          };
          if (
            entry.block.kind === "textBox" &&
            entry.block.wrapType === "behind"
          ) {
            context.behindText.push(paint);
          } else {
            paint(content);
          }
        }
      };
      paintOverBehindText({ composer, context, paint: paintContent });
    },
  );

  paintFloats(composer, frontFloats);
  composer.push(paintColumnSeparators(page));
  composer.push(paintFlowedNoteSeparators(page));
  pageFurniture.footnoteBand(composer);

  for (const layer of PAGE_LAYERS_OVER_BODY) {
    paintLayer[layer](composer);
  }

  return {
    pageNumber: page.number,
    widthPx: page.size.w,
    heightPx: page.size.h,
    orientation:
      page.orientation ??
      (page.size.w > page.size.h ? "landscape" : "portrait"),
    primitives: composer.primitives(),
    regions: composer.regions(),
    links,
    comments: buildCommentAnnotations(commentsById, commentRects),
  };
};

/** Which kind of region a fragment paints into. */
const FRAGMENT_REGION_KIND = {
  paragraph: HIT_REGION_KINDS.paragraph,
  table: HIT_REGION_KINDS.table,
  image: HIT_REGION_KINDS.image,
  textBox: HIT_REGION_KINDS.textBox,
} as const satisfies Record<Fragment["kind"], DisplayHitRegionKind>;

/** Whether the caller handed over the construct this document-wide gap names. */
const SUPPLIED_BY = {
  pageBorders: (furniture: PageFurnitureInputs) =>
    furniture.pageBorders !== undefined,
  watermark: (furniture: PageFurnitureInputs) =>
    furniture.watermark !== undefined ||
    furniture.watermarkByHeaderRId !== undefined,
} as const satisfies Record<
  (typeof DOCUMENT_FEATURE_GAPS)[number][0],
  (furniture: PageFurnitureInputs) => boolean
>;

/**
 * A document's display list, one page at a time.
 *
 * The tables a page refers to (faces, images), the bookmark targets a link can
 * resolve against, and the outline are properties of the whole document, so
 * they are computed once; a page's primitives are not, and an editor paints a
 * window of pages rather than all of them. Building every page to paint three
 * of them is the difference between work proportional to the screen and work
 * proportional to the document, which on a long one is the difference a reader
 * feels on every keystroke.
 *
 * A page is built at most once. `snapshot` returns what has been built so far,
 * so a caller that wants the whole list asks for every page first — which is
 * what {@link buildDisplayList} does.
 */
export type DisplayListBuilder = {
  readonly pageCount: number;
  /** The page at that index, built on first request and kept. */
  readonly pageAt: (pageIndex: number) => DisplayPage | undefined;
  /**
   * The list as far as it has been built. The tables grow as pages are built,
   * so a backend reads them after the page it is about to paint, never before.
   */
  readonly snapshot: () => DisplayList;
  /**
   * The image table entry a picture source was painted from, as this builder
   * interned it: a converted picture's entry holds the converted bytes.
   * `undefined` for a source no page built so far painted.
   */
  readonly imageOf: (src: string) => DisplayImageRef | undefined;
};

export const createDisplayListBuilder = ({
  cellTextMode = "interactive",
  splitRowText = "complete",
  splitFootnoteText = "complete",
  layout,
  blockLookup,
  metadata,
  pageBackground,
  documentFeatures,
  embeddedFonts,
  readVectorPicture,
  readTiffImage,
  comments,
  ...furniture
}: BuildDisplayListOptions): DisplayListBuilder => {
  const fonts = new FontTable(embeddedFonts ?? []);
  const images: ImageTable = new ImageTable(
    readVectorPicture === undefined
      ? undefined
      : (svg) => {
          const read = readVectorPicture({ svg, fonts, images });
          return read.isOk()
            ? { status: "drawn", picture: read.value }
            : { status: "undrawable", reason: read.error.message };
        },
    readTiffImage,
  );
  const unsupported = new UnsupportedCollector();
  const authorColors = new AuthorColorTable();
  const { bookmarkTargets, outline } = collectDocumentTargets(
    layout,
    blockLookup,
  );
  const commentsById = new Map<number, DisplayCommentInput>();
  for (const comment of comments ?? []) {
    commentsById.set(comment.id, comment);
  }

  // Nothing on a page betrays a page border or a watermark the caller withheld,
  // so the gap is stated once per document rather than per page. A
  // `DisplayUnsupported` carries a page index, so a document with no page has
  // nothing to attribute the gap to, and nothing was painted there to be
  // missing from.
  if (layout.pages.length > 0) {
    for (const [feature, detail] of DOCUMENT_FEATURE_GAPS) {
      if (SUPPLIED_BY[feature](furniture)) {
        continue;
      }
      if (documentFeatures !== undefined && !documentFeatures[feature]) {
        continue;
      }
      unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT[feature],
        pageIndex: FIRST_PAGE_INDEX,
        scope: "document",
        detail,
      });
    }
  }

  const sectionPageCounts = buildSectionPageCounts(layout.pages);
  const built = new Map<number, DisplayPage>();

  const pageAt = (pageIndex: number): DisplayPage | undefined => {
    const existing = built.get(pageIndex);
    if (existing !== undefined) {
      return existing;
    }
    const page = layout.pages[pageIndex];
    if (page === undefined) {
      return undefined;
    }
    const display = buildPage({
      cellTextMode,
      splitRowText,
      splitFootnoteText,
      page,
      pageIndex,
      totalPages: layout.pages.length,
      sectionPageCounts,
      blockLookup,
      pageBackground: pageBackground ?? DOC_CANVAS,
      bookmarkTargets,
      fonts,
      images,
      unsupported,
      authorColors,
      furniture,
      commentsById,
    });
    built.set(pageIndex, display);
    return display;
  };

  return {
    pageCount: layout.pages.length,
    pageAt,
    snapshot: () => ({
      // In layout order whichever order they were built in: a page's index is
      // its place in the document, not its place in a paint sequence.
      pages: [...built.entries()]
        .sort(([left], [right]) => left - right)
        .map(([, page]) => page),
      fonts: fonts.snapshot(),
      images: images.snapshot(),
      outline,
      metadata: metadata ?? {},
      unsupported: unsupported.snapshot(),
    }),
    imageOf: (src) => images.internedAs(src),
  };
};

/**
 * The whole document's display list. Every page is built, so the tables, the
 * outline and the gap report are complete; an editor that paints a window of
 * pages uses {@link createDisplayListBuilder} instead.
 */
export const buildDisplayList = (
  options: BuildDisplayListOptions,
): DisplayList => buildEveryPage(options).snapshot();

/** A builder with every page built, for a caller that reads its tables too. */
export const buildEveryPage = (
  options: BuildDisplayListOptions,
): DisplayListBuilder => {
  const builder = createDisplayListBuilder(options);
  for (let pageIndex = 0; pageIndex < builder.pageCount; pageIndex += 1) {
    builder.pageAt(pageIndex);
  }
  return builder;
};
