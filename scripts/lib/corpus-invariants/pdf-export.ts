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
 *   primitive, each chart or diagram preview paints its backdrop, and each
 *   filled or outlined text box paints a primitive in its region;
 * - display list to PDF: each page's content stream shows at least as many
 *   images, text runs and filled or stroked paths as the page's primitives
 *   ask for.
 *
 * An item missing on either hop counts as reported when the export recorded a
 * failure of a construct that can drop that kind of item on one of the item's
 * pages. Matching is by kind and page, not by item: an unsupported entry
 * names a construct and a page, never a model position.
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
  DisplayUnsupported,
} from "@stll/folio-core/display-list/types";
import {
  UNSUPPORTED_CONSTRUCT,
  type UnsupportedConstruct,
} from "@stll/folio-core/display-list/unsupportedConstructs";
import {
  writeDisplayListPdf,
  type WriteDisplayListPdfResult,
} from "@stll/folio-core/export-pdf";
import { installHeadlessMeasureProvider } from "@stll/folio-core/fonts/headlessMeasure";
import { layoutHeadlessDisplayList } from "@stll/folio-core/headless-display-list";
import type { HeadlessLayoutResult } from "@stll/folio-core/headless-layout";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "@stll/folio-core/layout-engine/measure/measureProvider";
import {
  type FlowBlock,
  isFloatingImageRun,
} from "@stll/folio-core/layout-engine/types";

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

/** The constructs whose report can account for a missing item of each kind. */
const REPORTING_CONSTRUCTS = {
  [PDF_ITEM_KINDS.picture]: [
    UNSUPPORTED_CONSTRUCT.imageFormat,
    UNSUPPORTED_CONSTRUCT.imageSource,
    ...BLOCK_CONSTRUCTS,
  ],
  [PDF_ITEM_KINDS.shape]: [
    UNSUPPORTED_CONSTRUCT.textBoxGradientFill,
    UNSUPPORTED_CONSTRUCT.unresolvedColor,
    ...BLOCK_CONSTRUCTS,
  ],
  [PDF_ITEM_KINDS.text]: [UNSUPPORTED_CONSTRUCT.hiddenRun, ...BLOCK_CONSTRUCTS],
} as const satisfies Record<PdfItemKind, readonly UnsupportedConstruct[]>;

/**
 * Characters a comparison can expect on the page: no whitespace, no
 * default-ignorable code points (soft hyphens, joiners, bidi controls) and no
 * controls, none of which paints a glyph of its own.
 */
const UNPAINTED_CODE_POINT = /[\s\p{Default_Ignorable_Code_Point}\p{Cc}]/u;

/**
 * Upper case on both sides, because `w:caps` and small capitals paint a run's
 * text in another case than the model holds; upper rather than lower so that
 * `ß` and the `SS` it capitalises to compare equal.
 */
const comparableCodePoints = (text: string): string[] =>
  [...text.normalize("NFC").toUpperCase()].filter(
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

/** One item the layout placed, with the pages and blocks it belongs to. */
type PlacedItem =
  | {
      readonly kind: typeof PDF_ITEM_KINDS.text;
      readonly pages: ReadonlySet<number>;
      /** Its own block first, then every enclosing block, innermost first. */
      readonly scopes: readonly string[];
      readonly codePoints: readonly string[];
      readonly item: string;
    }
  | {
      readonly kind: typeof PDF_ITEM_KINDS.picture;
      readonly pages: ReadonlySet<number>;
      readonly src: string;
      readonly item: string;
    }
  | {
      readonly kind: typeof PDF_ITEM_KINDS.shape;
      readonly pages: ReadonlySet<number>;
      readonly shape: "preview" | "textBox";
      readonly scopes: readonly string[];
      readonly item: string;
    };

type BlockVisit = {
  readonly pages: ReadonlySet<number>;
  /** Enclosing blocks, innermost first. */
  readonly enclosing: readonly string[];
  readonly into: PlacedItem[];
};

const visitBlock = (
  block: FlowBlock,
  { pages, enclosing, into }: BlockVisit,
  rows?: ReadonlySet<number>,
): void => {
  const blockId = String(block.id);
  const scopes = [blockId, ...enclosing];
  switch (block.kind) {
    case "paragraph": {
      for (const run of block.runs) {
        if (run.kind === "text") {
          const codePoints = comparableCodePoints(run.text);
          if (codePoints.length > 0) {
            into.push({
              kind: PDF_ITEM_KINDS.text,
              pages,
              scopes,
              codePoints,
              item: `text run ${JSON.stringify(snippetOf(run.text))} in block ${blockId}${pmRangeOf(run)}`,
            });
          }
          continue;
        }
        if (run.kind !== "image") {
          continue;
        }
        const placement = isFloatingImageRun(run) ? "floating" : "inline";
        if (run.preview !== undefined) {
          into.push({
            kind: PDF_ITEM_KINDS.shape,
            pages,
            shape: "preview",
            scopes,
            item: `${placement} ${run.preview.kind} preview in block ${blockId}${pmRangeOf(run)}`,
          });
        } else if (run.src !== "") {
          into.push({
            kind: PDF_ITEM_KINDS.picture,
            pages,
            src: run.src,
            item: `${placement} picture in block ${blockId}${pmRangeOf(run)}`,
          });
        }
      }
      return;
    }
    case "image": {
      if (block.preview !== undefined) {
        into.push({
          kind: PDF_ITEM_KINDS.shape,
          pages,
          shape: "preview",
          scopes,
          item: `${block.preview.kind} preview block ${blockId}${pmRangeOf(block)}`,
        });
      } else if (block.src !== "") {
        into.push({
          kind: PDF_ITEM_KINDS.picture,
          pages,
          src: block.src,
          item: `picture block ${blockId}${pmRangeOf(block)}`,
        });
      }
      return;
    }
    case "table": {
      for (const [rowIndex, row] of block.rows.entries()) {
        if (rows !== undefined && !rows.has(rowIndex)) {
          continue;
        }
        for (const cell of row.cells) {
          for (const child of cell.blocks) {
            visitBlock(child, { pages, enclosing: scopes, into });
          }
        }
      }
      return;
    }
    case "textBox": {
      const outlined =
        block.outlineWidth !== undefined &&
        block.outlineWidth > 0 &&
        block.outlineStyle !== "none";
      if (
        block.fillColor !== undefined ||
        block.fillGradient !== undefined ||
        outlined
      ) {
        into.push({
          kind: PDF_ITEM_KINDS.shape,
          pages,
          shape: "textBox",
          scopes,
          item: `text box ${blockId} fill or outline${pmRangeOf(block)}`,
        });
      }
      for (const child of block.content) {
        visitBlock(child, { pages, enclosing: scopes, into });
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

type PlacedBlock = {
  readonly block: FlowBlock;
  readonly pages: Set<number>;
  /** For a table, the rows its fragments show; every row of a nested one. */
  readonly rows: Set<number>;
};

/**
 * Every item the body's fragments place, once each.
 *
 * A paragraph or table split across pages has a fragment on each, so items
 * are collected per block over the union of its fragments rather than per
 * fragment, and carry every page the block appears on.
 */
export const placedItems = (
  laidOut: Pick<HeadlessLayoutResult, "layout" | "blockLookup">,
): PlacedItem[] => {
  const blocks = new Map<string, PlacedBlock>();
  for (const [pageIndex, page] of laidOut.layout.pages.entries()) {
    for (const fragment of page.fragments) {
      const blockId = String(fragment.blockId);
      const entry = laidOut.blockLookup.get(blockId);
      // The builder reports a fragment without a block as `missingBlock`;
      // there is nothing here to enumerate.
      if (entry === undefined) {
        continue;
      }
      const placed = blocks.get(blockId) ?? {
        block: entry.block,
        pages: new Set<number>(),
        rows: new Set<number>(),
      };
      placed.pages.add(pageIndex);
      if (fragment.kind === "table") {
        for (let row = fragment.fromRow; row < fragment.toRow; row += 1) {
          placed.rows.add(row);
        }
      }
      blocks.set(blockId, placed);
    }
  }
  const items: PlacedItem[] = [];
  for (const { block, pages, rows } of blocks.values()) {
    visitBlock(
      block,
      { pages, enclosing: [], into: items },
      block.kind === "table" ? rows : undefined,
    );
  }
  return items;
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
  /** Filled or stroked primitives, by the block whose region holds them. */
  readonly shapes: Map<string, number>;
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
    shapes: new Map(),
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
        if (
          primitive.fill !== undefined &&
          sameColor(primitive.fill, PREVIEW_BACKGROUND)
        ) {
          drawn.previews += 1;
        }
        drawn.shapes.set(owner, (drawn.shapes.get(owner) ?? 0) + 1);
        return;
      case "line":
      case "polygon":
      case "polyline":
        drawn.shapes.set(owner, (drawn.shapes.get(owner) ?? 0) + 1);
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

type ReportedPages = (kind: PdfItemKind, pages: ReadonlySet<number>) => boolean;

const reportedPages = (
  unsupported: readonly DisplayUnsupported[],
): ReportedPages => {
  const byConstruct = new Map<string, Set<number>>();
  for (const { construct, pageIndex } of unsupported) {
    const pages = byConstruct.get(construct) ?? new Set<number>();
    pages.add(pageIndex);
    byConstruct.set(construct, pages);
  }
  return (kind, pages) =>
    REPORTING_CONSTRUCTS[kind].some((construct) => {
      const reported = byConstruct.get(construct);
      return (
        reported !== undefined && [...pages].some((page) => reported.has(page))
      );
    });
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
    case PDF_ITEM_KINDS.shape: {
      if (placed.shape === "preview") {
        if (drawn.previews === 0) {
          return false;
        }
        drawn.previews -= 1;
        return true;
      }
      const scope = placed.scopes.find(
        (candidate) => (drawn.shapes.get(candidate) ?? 0) > 0,
      );
      if (scope === undefined) {
        return false;
      }
      drawn.shapes.set(scope, (drawn.shapes.get(scope) ?? 0) - 1);
      return true;
    }
    default: {
      const unreachable: never = placed;
      return panic(`unhandled placed item: ${JSON.stringify(unreachable)}`);
    }
  }
};

/**
 * The first hop: every placed item has primitives in the display list, or the
 * display list reports a construct that can drop it on one of its pages.
 */
export const displayListDrops = (
  laidOut: Pick<HeadlessLayoutResult, "layout" | "blockLookup">,
  list: DisplayList,
): SilentDrop[] => {
  const drawn = drawnContent(list);
  const reported = reportedPages(list.unsupported);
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
  for (const placed of placedItems(laidOut)) {
    if (
      claimDrawn(placed, drawn, keyOfSource) ||
      reported(placed.kind, placed.pages)
    ) {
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
        // A solid stroke is one path; other strokes are drawn edge by edge
        // and may skip a degenerate edge, so they promise nothing countable.
        if (primitive.fill !== undefined) expected.fill += 1;
        if (primitive.stroke?.pattern === "solid") expected.stroke += 1;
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
const TEXT_OBJECT = /^BT$/gmu;
const FILL_PAINT = /^f\*?$/gmu;
const STROKE_PAINT = /^S$/gmu;

const countOf = (pattern: RegExp, text: string): number =>
  text.match(pattern)?.length ?? 0;

const OBJECT_HEADER = /(\d+) 0 obj\n/uy;
const STREAM_LENGTH = /\/Length (\d+)>>$/u;
const STREAM_START = "stream\n";
const STREAM_END = "\nendstream\nendobj\n";
const OBJECT_END = "\nendobj\n";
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
}> {}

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
    const data = stream.dict.includes("/FlateDecode")
      ? inflateSync(stream.data)
      : stream.data;
    streams.push(Buffer.from(data).toString("latin1"));
  }
  return Result.ok(streams);
};

const UNDRAWABLE_IMAGE_DETAIL = /^image (\d+): /u;

/**
 * The second hop: every page's content stream shows at least as many images,
 * text runs and painted paths as its primitives ask for, apart from the images
 * the writer reported it could not carry.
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
      text: countOf(TEXT_OBJECT, stream),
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
      layoutHeadlessDisplayList(input),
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

/** Both hops' silent drops, in page order within each hop. */
export const silentDrops = ({
  laidOut,
  list,
  written,
}: AuditableExport): Result<SilentDrop[], PdfStructureError> =>
  pdfDrops(list, written).map((painted) =>
    displayListDrops(laidOut, list).concat(painted),
  );

export type PdfExportAudit =
  | { readonly status: "export-failed"; readonly reason: string }
  | {
      readonly status: "audited";
      readonly pageCount: number;
      readonly drops: readonly SilentDrop[];
    };

export const auditPdfExport = async (
  input: ArrayBuffer,
  timings: StageTimings = {},
): Promise<PdfExportAudit> => {
  const exported = await exportForAudit(input, timings);
  if (exported.isErr()) {
    return { status: "export-failed", reason: exported.error.message };
  }
  const drops = await timeStage(timings, "audit", () =>
    silentDrops(exported.value),
  );
  if (drops.isErr()) {
    return { status: "export-failed", reason: drops.error.message };
  }
  return {
    status: "audited",
    pageCount: exported.value.list.pages.length,
    drops: drops.value,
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
  // One failure per kind and hop: the census groups by message, and the item
  // itself is in the scoped run's artifact.
  const seen = new Set<string>();
  const failures = audit.drops.flatMap(({ kind, layer }) => {
    const message = `${kind} missing from the ${layer} with no reported failure`;
    if (seen.has(message)) return [];
    seen.add(message);
    return [
      failureFromAssertion(EXTENDED_CORPUS_INVARIANTS.pdfExport, message),
    ];
  });
  return { status: "evaluated", failures, timings };
};
