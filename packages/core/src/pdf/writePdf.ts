import { Result, TaggedError, type TaggedErrorClass } from "better-result";
/**
 * The PDF backend's entry point.
 *
 * Two calls with the same display list and the same timestamp produce the
 * same bytes. That is a hard requirement rather than a nicety: it is what
 * makes an export diffable, cacheable and comparable against a golden file,
 * and every design decision below that looks fussy (one number formatter,
 * resource names from sorted keys, a `/ID` hashed from the body, a fixed
 * deflate level) exists to keep it true. Nothing here reads a clock or a
 * random source.
 */
import { createHash } from "node:crypto";

import type {
  DisplayCommentAnnotation,
  DisplayLink,
  DisplayList,
  DisplayOutlineEntry,
  DisplayPage,
  DisplayUnsupported,
  DisplayVectorPicture,
} from "../display-list/types";
import { UNSUPPORTED_CONSTRUCT } from "../display-list/unsupportedConstructs";
import { getShaper } from "../shaping/shaper";
import { encodeUtf8 } from "../utils/textEncoding";
import {
  collectResources,
  type ContentPart,
  type ContentResources,
  renderContentStream,
} from "./contentStream";
import {
  type PdfFontSource,
  type PdfSubstitution,
  prepareFonts,
} from "./fonts";
import {
  decodeImage,
  MAX_PDF_DOCUMENT_PNG_PIXELS,
  type PdfImageSamples,
} from "./images";
import {
  createPdfDocument,
  pdfArray,
  pdfAsciiString,
  pdfDict,
  type PdfDocument,
  pdfFlateStream,
  pdfName,
  pdfNull,
  pdfNumber,
  pdfNumberArray,
  type PdfRef,
  pdfStream,
  pdfTextString,
  type PdfValue,
} from "./objects";
import { displayPointToPdf, pxToPt } from "./pageSpace";
import { collectUsage, paintPage, paintPicture } from "./paint";

export type { PdfFontSource, PdfSubstitution } from "./fonts";

export type WritePdfOptions = {
  readonly fonts: PdfFontSource;
  /**
   * Creation and modification instant stamped into the PDF, ISO-8601.
   * Required rather than defaulted so a caller cannot get a
   * nondeterministic document by omission.
   */
  readonly timestamp: string;
  readonly producer?: string;
  /**
   * Refuse to write a document containing a code point no supplied face can
   * encode, instead of painting `.notdef` and reporting it. For a caller that
   * would rather fail than hand a reader a page of empty boxes.
   */
  readonly strictGlyphCoverage?: boolean;
};

/**
 * A code point no binary of its face could encode. It is painted as `.notdef`
 * and reported here, never dropped and never silently substituted: a reader
 * cannot tell an empty box from a character the document never had, and every
 * such code point collapses onto glyph 0, so even `/ToUnicode` cannot tell
 * them apart afterwards.
 */
export type PdfUnencodable = {
  readonly codePoint: number;
  readonly family: string;
  readonly weight: number;
  readonly italic: boolean;
};

export type WritePdfResult = {
  readonly bytes: Uint8Array;
  /** Faces the font source could not supply, painted with a base-14 stand-in. */
  readonly substitutions: readonly PdfSubstitution[];
  /** Code points painted as `.notdef` because no supplied face covers them. */
  readonly unencodable: readonly PdfUnencodable[];
  /**
   * Images this backend cannot represent (`imageFormat`), and what a picture
   * it does draw leaves out (`pictureOmission`), one entry per page that draws
   * one. An image left out leaves its box empty: one picture does not cost a
   * reader the rest of the document, and an empty box nobody reported would be
   * a silent loss.
   */
  readonly unsupported: readonly DisplayUnsupported[];
};

const WritePdfErrorBase: TaggedErrorClass<"WritePdfError"> =
  TaggedError("WritePdfError");

export class WritePdfError extends WritePdfErrorBase<{
  message: string;
  cause?: unknown;
}> {}

const DEFAULT_PRODUCER = "folio";

/** How many code points the strict-coverage refusal names before counting. */
const UNENCODABLE_SAMPLE = 5;

const HEX_DIGITS = 4;

const formatCodePoint = (codePoint: number): string =>
  `U+${codePoint.toString(16).toUpperCase().padStart(HEX_DIGITS, "0")}`;

const describeUnencodable = (points: readonly PdfUnencodable[]): string => {
  const named = points
    .slice(0, UNENCODABLE_SAMPLE)
    .map(({ codePoint }) => formatCodePoint(codePoint))
    .join(", ");
  const rest = points.length - Math.min(points.length, UNENCODABLE_SAMPLE);
  const suffix = rest === 0 ? "" : `, and ${String(rest)} more`;
  return `no supplied face can encode ${String(points.length)} code point${points.length === 1 ? "" : "s"}: ${named}${suffix}`;
};

/** Every `/ProcSet` folio's own output can need. */
const PROC_SET = ["PDF", "Text", "ImageB", "ImageC", "ImageI"] as const;

const pad = (value: number, width: number): string =>
  String(value).padStart(width, "0");

const YEAR_DIGITS = 4;
const FIELD_DIGITS = 2;

/**
 * `D:YYYYMMDDHHmmSS+00'00'`. The instant is written in UTC whatever offset
 * the caller's ISO string carried: one instant has one representation here,
 * so two callers who name the same moment get the same bytes.
 */
const formatPdfDate = (timestamp: string): Result<string, WritePdfError> => {
  const milliseconds = Date.parse(timestamp);
  if (Number.isNaN(milliseconds)) {
    return Result.err(
      new WritePdfError({
        message: `timestamp is not an ISO-8601 instant: ${timestamp}`,
      }),
    );
  }
  const date = new Date(milliseconds);
  return Result.ok(
    `D:${pad(date.getUTCFullYear(), YEAR_DIGITS)}${pad(date.getUTCMonth() + 1, FIELD_DIGITS)}${pad(date.getUTCDate(), FIELD_DIGITS)}${pad(date.getUTCHours(), FIELD_DIGITS)}${pad(date.getUTCMinutes(), FIELD_DIGITS)}${pad(date.getUTCSeconds(), FIELD_DIGITS)}+00'00'`,
  );
};

/**
 * A `/URI` is a byte string, so anything above ASCII is percent-encoded as
 * UTF-8 rather than written raw.
 */
const asciiUri = (href: string): string => {
  const LAST_ASCII = 0x7e;
  let out = "";
  for (const character of href) {
    out +=
      (character.codePointAt(0) ?? 0) <= LAST_ASCII
        ? character
        : encodeURIComponent(character);
  }
  return out;
};

const buildImageObject = (
  document: PdfDocument,
  samples: PdfImageSamples,
): PdfRef => {
  const alphaRef =
    samples.alpha === undefined
      ? undefined
      : document.add(
          pdfFlateStream(
            [
              ["Type", pdfName("XObject")],
              ["Subtype", pdfName("Image")],
              ["Width", pdfNumber(samples.widthPx)],
              ["Height", pdfNumber(samples.heightPx)],
              ["ColorSpace", pdfName("DeviceGray")],
              ["BitsPerComponent", pdfNumber(samples.alpha.bitsPerComponent)],
            ],
            samples.alpha.data,
          ),
        );
  const entries = [
    ["Type", pdfName("XObject")],
    ["Subtype", pdfName("Image")],
    ["Width", pdfNumber(samples.widthPx)],
    ["Height", pdfNumber(samples.heightPx)],
    ["ColorSpace", samples.colorSpace],
    ["BitsPerComponent", pdfNumber(samples.bitsPerComponent)],
    [
      "Decode",
      samples.decode === undefined ? undefined : pdfNumberArray(samples.decode),
    ],
    ["SMask", alphaRef],
  ] as const satisfies readonly (readonly [string, PdfValue | undefined])[];
  return samples.encoding === "jpeg"
    ? document.add(
        pdfStream(
          pdfDict([...entries, ["Filter", pdfName("DCTDecode")]]),
          samples.data,
        ),
      )
    : document.add(pdfFlateStream(entries, samples.data));
};

type ResourceDictOptions = {
  readonly resources: ContentResources;
  readonly fontRefs: ReadonlyMap<number, PdfRef>;
  readonly imageRefs: ReadonlyMap<number, PdfRef>;
};

const buildResources = ({
  resources,
  fontRefs,
  imageRefs,
}: ResourceDictOptions): PdfValue => {
  const fontEntries = [...resources.fontNames].map(
    ([resourceIndex, name]) => [name, fontRefs.get(resourceIndex)] as const,
  );
  const imageEntries = [...resources.imageNames].map(
    ([imageIndex, name]) => [name, imageRefs.get(imageIndex)] as const,
  );
  const stateEntries = [...resources.extGStateNames].map(
    ([alpha, name]) =>
      [
        name,
        pdfDict([
          ["Type", pdfName("ExtGState")],
          ["ca", pdfNumber(Number(alpha))],
          ["CA", pdfNumber(Number(alpha))],
        ]),
      ] as const,
  );
  return pdfDict([
    ["ProcSet", pdfArray(PROC_SET.map(pdfName))],
    ["Font", fontEntries.length === 0 ? undefined : pdfDict(fontEntries)],
    ["XObject", imageEntries.length === 0 ? undefined : pdfDict(imageEntries)],
    [
      "ExtGState",
      stateEntries.length === 0 ? undefined : pdfDict(stateEntries),
    ],
  ]);
};

type BuildPictureObjectOptions = {
  readonly document: PdfDocument;
  readonly picture: DisplayVectorPicture;
  readonly parts: readonly ContentPart[];
  readonly fontRefs: ReadonlyMap<number, PdfRef>;
  readonly imageRefs: ReadonlyMap<number, PdfRef>;
};

/**
 * A vector picture as one object every page that shows it draws from. It is a
 * group, so a washed-out picture fades as a whole and not mark by mark.
 */
const buildPictureObject = ({
  document,
  picture,
  parts,
  fontRefs,
  imageRefs,
}: BuildPictureObjectOptions): PdfRef => {
  const resources = collectResources(parts);
  return document.add(
    pdfFlateStream(
      [
        ["Type", pdfName("XObject")],
        ["Subtype", pdfName("Form")],
        ["BBox", pdfNumberArray([0, 0, picture.widthPx, picture.heightPx])],
        ["Group", pdfDict([["S", pdfName("Transparency")]])],
        ["Resources", buildResources({ resources, fontRefs, imageRefs })],
      ],
      encodeUtf8(renderContentStream(parts, resources)),
    ),
  );
};

type DestinationOptions = {
  readonly pageRefs: readonly PdfRef[];
  readonly pages: readonly DisplayPage[];
  readonly pageIndex: number;
  readonly yPx: number;
};

/**
 * `/XYZ` with a null x and zoom: the reader scrolls the point to the top of
 * the window and leaves the horizontal position and magnification alone.
 */
const buildDestination = ({
  pageRefs,
  pages,
  pageIndex,
  yPx,
}: DestinationOptions): Result<PdfValue, WritePdfError> => {
  const pageRef = pageRefs[pageIndex];
  const page = pages[pageIndex];
  if (pageRef === undefined || page === undefined) {
    return Result.err(
      new WritePdfError({
        message: `destination names page ${String(pageIndex)}, which does not exist`,
      }),
    );
  }
  const point = displayPointToPdf(page.heightPx, 0, yPx);
  return Result.ok(
    pdfArray([pageRef, pdfName("XYZ"), pdfNull, pdfNumber(point.y), pdfNull]),
  );
};

type LinkAnnotationOptions = {
  readonly document: PdfDocument;
  readonly link: DisplayLink;
  readonly page: DisplayPage;
  readonly pages: readonly DisplayPage[];
  readonly pageRefs: readonly PdfRef[];
};

const buildLinkAnnotation = ({
  document,
  link,
  page,
  pages,
  pageRefs,
}: LinkAnnotationOptions): Result<PdfRef, WritePdfError> => {
  // Annotation rectangles live in default user space, untouched by the
  // content stream's CTM, so they run the page matrix themselves.
  const topLeft = displayPointToPdf(
    page.heightPx,
    link.rect.xPx,
    link.rect.yPx,
  );
  const bottomRight = displayPointToPdf(
    page.heightPx,
    link.rect.xPx + link.rect.widthPx,
    link.rect.yPx + link.rect.heightPx,
  );
  let action: PdfValue | undefined;
  let destination: PdfValue | undefined;
  switch (link.target.kind) {
    case "external":
      action = pdfDict([
        ["S", pdfName("URI")],
        ["URI", pdfAsciiString(asciiUri(link.target.href))],
      ]);
      break;
    case "page": {
      const built = buildDestination({
        pageRefs,
        pages,
        pageIndex: link.target.pageIndex,
        yPx: link.target.yPx,
      });
      if (built.isErr()) {
        return Result.err(built.error);
      }
      destination = built.value;
      break;
    }
    default: {
      const unreachable: never = link.target;
      return Result.err(
        new WritePdfError({
          message: `unhandled link target: ${JSON.stringify(unreachable)}`,
        }),
      );
    }
  }
  return Result.ok(
    document.add(
      pdfDict([
        ["Type", pdfName("Annot")],
        ["Subtype", pdfName("Link")],
        [
          "Rect",
          pdfNumberArray([
            Math.min(topLeft.x, bottomRight.x),
            Math.min(topLeft.y, bottomRight.y),
            Math.max(topLeft.x, bottomRight.x),
            Math.max(topLeft.y, bottomRight.y),
          ]),
        ],
        ["Border", pdfNumberArray([0, 0, 0])],
        [
          "Contents",
          link.tooltip === undefined ? undefined : pdfTextString(link.tooltip),
        ],
        ["A", action],
        ["Dest", destination],
      ]),
    ),
  );
};

type CommentAnnotationOptions = {
  readonly document: PdfDocument;
  readonly comment: DisplayCommentAnnotation;
  readonly page: DisplayPage;
};

const buildCommentAnnotation = ({
  document,
  comment,
  page,
}: CommentAnnotationOptions): Result<PdfRef, WritePdfError> => {
  const rect = comment.rects.at(-1);
  if (rect === undefined) {
    return Result.err(
      new WritePdfError({
        message: `comment ${String(comment.commentId)} has no anchor rectangle`,
      }),
    );
  }
  const topLeft = displayPointToPdf(page.heightPx, rect.xPx, rect.yPx);
  const bottomRight = displayPointToPdf(
    page.heightPx,
    rect.xPx + rect.widthPx,
    rect.yPx + rect.heightPx,
  );
  return Result.ok(
    document.add(
      pdfDict([
        ["Type", pdfName("Annot")],
        ["Subtype", pdfName("Text")],
        [
          "Rect",
          pdfNumberArray([
            Math.min(topLeft.x, bottomRight.x),
            Math.min(topLeft.y, bottomRight.y),
            Math.max(topLeft.x, bottomRight.x),
            Math.max(topLeft.y, bottomRight.y),
          ]),
        ],
        ["Contents", pdfTextString(comment.contents)],
        ["T", pdfTextString(comment.author)],
        ["Name", pdfName("Comment")],
        ["NM", pdfAsciiString(`folio-comment-${String(comment.commentId)}`)],
      ]),
    ),
  );
};

type OutlineNode = {
  readonly entry: DisplayOutlineEntry;
  readonly children: OutlineNode[];
  readonly ref: PdfRef;
};

const buildOutlineTree = (
  entries: readonly DisplayOutlineEntry[],
  document: PdfDocument,
): readonly OutlineNode[] => {
  const roots: OutlineNode[] = [];
  const ancestors: OutlineNode[] = [];
  for (const entry of entries) {
    const node: OutlineNode = { entry, children: [], ref: document.allocate() };
    while ((ancestors.at(-1)?.entry.level ?? -1) >= entry.level) {
      ancestors.pop();
    }
    const parent = ancestors.at(-1);
    if (parent === undefined) {
      roots.push(node);
    } else {
      parent.children.push(node);
    }
    ancestors.push(node);
  }
  return roots;
};

/** Every node is open, so a node's `/Count` is its whole subtree. */
const openDescendantCount = (nodes: readonly OutlineNode[]): number =>
  nodes.reduce(
    (total, node) => total + 1 + openDescendantCount(node.children),
    0,
  );

type DefineOutlineOptions = {
  readonly document: PdfDocument;
  readonly nodes: readonly OutlineNode[];
  readonly parentRef: PdfRef;
  readonly pages: readonly DisplayPage[];
  readonly pageRefs: readonly PdfRef[];
};

const defineOutlineNodes = ({
  document,
  nodes,
  parentRef,
  pages,
  pageRefs,
}: DefineOutlineOptions): WritePdfError | null => {
  for (const [index, node] of nodes.entries()) {
    const destination = buildDestination({
      pageRefs,
      pages,
      pageIndex: node.entry.pageIndex,
      yPx: node.entry.yPx,
    });
    if (destination.isErr()) {
      return destination.error;
    }
    const childCount = openDescendantCount(node.children);
    document.define(
      node.ref,
      pdfDict([
        ["Title", pdfTextString(node.entry.title)],
        ["Parent", parentRef],
        ["Prev", nodes[index - 1]?.ref],
        ["Next", nodes[index + 1]?.ref],
        ["First", node.children.at(0)?.ref],
        ["Last", node.children.at(-1)?.ref],
        ["Count", childCount === 0 ? undefined : pdfNumber(childCount)],
        ["Dest", destination.value],
      ]),
    );
    const error = defineOutlineNodes({
      document,
      nodes: node.children,
      parentRef: node.ref,
      pages,
      pageRefs,
    });
    if (error !== null) {
      return error;
    }
  }
  return null;
};

/**
 * Writes the display list as a PDF.
 *
 * Asynchronous for one reason: a run in a script that shapes needs the shaper,
 * and the shaper is fetched the first time a document actually contains one. A
 * document in Latin, Cyrillic or Greek never awaits anything but the resolved
 * promise this returns.
 */
export const writePdf = async (
  list: DisplayList,
  options: WritePdfOptions,
): Promise<Result<WritePdfResult, WritePdfError>> => {
  if (list.pages.length === 0) {
    return Result.err(
      new WritePdfError({ message: "a PDF needs at least one page" }),
    );
  }
  const stamp = formatPdfDate(options.timestamp);
  if (stamp.isErr()) {
    return Result.err(stamp.error);
  }
  const usage = collectUsage(list.pages, list.fonts.length, list.images);
  if (usage.isErr()) {
    return Result.err(
      new WritePdfError({ message: usage.error.message, cause: usage.error }),
    );
  }

  const document = createPdfDocument();
  // Allocated up front and in this order, so the object numbers of the
  // document's spine never depend on what the pages happen to contain.
  const catalogRef = document.allocate();
  const pagesRef = document.allocate();
  const infoRef = document.allocate();
  const pageRefs = list.pages.map(() => document.allocate());

  // The one place the artifact is resolved for painting, and only once a run
  // that needs it has actually been found.
  const shaper =
    usage.value.shapedRunsByFont.size === 0 ? null : await getShaper();

  const { byFontIndex, fontRefByResourceIndex, substitutions, unencodable } =
    prepareFonts({
      document,
      faces: list.fonts,
      usedCodePoints: usage.value.codePointsByFont,
      shapedRuns: usage.value.shapedRunsByFont,
      shaper,
      source: options.fonts,
    });
  if (options.strictGlyphCoverage === true && unencodable.length > 0) {
    return Result.err(
      new WritePdfError({ message: describeUnencodable(unencodable) }),
    );
  }

  const imageRefs = new Map<number, PdfRef>();
  const unsupported: DisplayUnsupported[] = [];
  const pictures = new Map<number, DisplayVectorPicture>();
  const pngPixelBudget = { remainingPixels: MAX_PDF_DOCUMENT_PNG_PIXELS };
  for (const [imageIndex, pageIndices] of [...usage.value.imagePages].sort(
    ([left], [right]) => left - right,
  )) {
    const source = list.images[imageIndex];
    if (source === undefined) {
      return Result.err(
        new WritePdfError({
          message: `image ${String(imageIndex)} is outside the image table`,
        }),
      );
    }
    // An image left out is `imageFormat`; what a drawn picture leaves out of
    // itself is `pictureOmission`, so a reader can still expect the picture.
    const report = (
      construct:
        | typeof UNSUPPORTED_CONSTRUCT.imageFormat
        | typeof UNSUPPORTED_CONSTRUCT.pictureOmission,
      reason: string,
    ): void => {
      for (const pageIndex of pageIndices) {
        unsupported.push({
          construct,
          pageIndex,
          detail: `image ${String(imageIndex)}: ${reason}`,
        });
      }
    };
    if (source.format === "svg") {
      if (source.vector?.status !== "drawn") {
        report(
          UNSUPPORTED_CONSTRUCT.imageFormat,
          source.vector?.reason ?? "the SVG was not read for PDF",
        );
        continue;
      }
      pictures.set(imageIndex, source.vector.picture);
      for (const omission of source.vector.picture.omissions) {
        report(UNSUPPORTED_CONSTRUCT.pictureOmission, omission);
      }
      continue;
    }
    const decoded = decodeImage(source, pngPixelBudget);
    if (decoded.isErr()) {
      report(UNSUPPORTED_CONSTRUCT.imageFormat, decoded.error.message);
      continue;
    }
    imageRefs.set(imageIndex, buildImageObject(document, decoded.value));
  }

  // After every raster, because a picture's own images are among them.
  const rasters = new Set(imageRefs.keys());
  for (const [imageIndex, picture] of pictures) {
    imageRefs.set(
      imageIndex,
      buildPictureObject({
        document,
        picture,
        parts: paintPicture({ picture, fonts: byFontIndex, images: rasters }),
        fontRefs: fontRefByResourceIndex,
        imageRefs,
      }),
    );
  }

  const paintedImages = new Set(imageRefs.keys());

  const outlineRoots = buildOutlineTree(list.outline, document);
  const outlineRef =
    outlineRoots.length === 0 ? undefined : document.allocate();

  // A comment range may cross runs, lines and pages. PDF represents it as one
  // text annotation, anchored at the final painted rectangle as Word does.
  const commentLocations = new Map<
    number,
    { readonly pageIndex: number; readonly comment: DisplayCommentAnnotation }
  >();
  for (const [pageIndex, page] of list.pages.entries()) {
    for (const comment of page.comments) {
      commentLocations.set(comment.commentId, { pageIndex, comment });
    }
  }

  for (const [pageIndex, page] of list.pages.entries()) {
    const pageRef = pageRefs[pageIndex];
    if (pageRef === undefined) {
      return Result.err(
        new WritePdfError({
          message: `page ${String(pageIndex)} lost its object`,
        }),
      );
    }
    const parts = paintPage({
      page,
      fonts: byFontIndex,
      images: paintedImages,
      pictures,
    });
    const resources = collectResources(parts);
    const contentRef = document.add(
      pdfFlateStream([], encodeUtf8(renderContentStream(parts, resources))),
    );
    const annotationRefs: PdfRef[] = [];
    for (const link of page.links) {
      const annotation = buildLinkAnnotation({
        document,
        link,
        page,
        pages: list.pages,
        pageRefs,
      });
      if (annotation.isErr()) {
        return Result.err(annotation.error);
      }
      annotationRefs.push(annotation.value);
    }
    for (const {
      pageIndex: commentPageIndex,
      comment,
    } of commentLocations.values()) {
      if (commentPageIndex !== pageIndex) {
        continue;
      }
      const annotation = buildCommentAnnotation({ document, comment, page });
      if (annotation.isErr()) {
        return Result.err(annotation.error);
      }
      annotationRefs.push(annotation.value);
    }
    document.define(
      pageRef,
      pdfDict([
        ["Type", pdfName("Page")],
        ["Parent", pagesRef],
        [
          "MediaBox",
          pdfNumberArray([0, 0, pxToPt(page.widthPx), pxToPt(page.heightPx)]),
        ],
        [
          "Resources",
          buildResources({
            resources,
            fontRefs: fontRefByResourceIndex,
            imageRefs,
          }),
        ],
        ["Contents", contentRef],
        [
          "Annots",
          annotationRefs.length === 0 ? undefined : pdfArray(annotationRefs),
        ],
      ]),
    );
  }

  if (outlineRef !== undefined) {
    const error = defineOutlineNodes({
      document,
      nodes: outlineRoots,
      parentRef: outlineRef,
      pages: list.pages,
      pageRefs,
    });
    if (error !== null) {
      return Result.err(error);
    }
    document.define(
      outlineRef,
      pdfDict([
        ["Type", pdfName("Outlines")],
        ["First", outlineRoots.at(0)?.ref],
        ["Last", outlineRoots.at(-1)?.ref],
        ["Count", pdfNumber(openDescendantCount(outlineRoots))],
      ]),
    );
  }

  document.define(
    pagesRef,
    pdfDict([
      ["Type", pdfName("Pages")],
      ["Kids", pdfArray(pageRefs)],
      ["Count", pdfNumber(pageRefs.length)],
    ]),
  );
  document.define(
    catalogRef,
    pdfDict([
      ["Type", pdfName("Catalog")],
      ["Pages", pagesRef],
      ["Outlines", outlineRef],
      [
        "PageMode",
        outlineRef === undefined ? undefined : pdfName("UseOutlines"),
      ],
    ]),
  );
  const { metadata } = list;
  document.define(
    infoRef,
    pdfDict([
      [
        "Title",
        metadata.title === undefined
          ? undefined
          : pdfTextString(metadata.title),
      ],
      [
        "Author",
        metadata.author === undefined
          ? undefined
          : pdfTextString(metadata.author),
      ],
      [
        "Subject",
        metadata.subject === undefined
          ? undefined
          : pdfTextString(metadata.subject),
      ],
      [
        "Keywords",
        metadata.keywords === undefined
          ? undefined
          : pdfTextString(metadata.keywords),
      ],
      ["Producer", pdfTextString(options.producer ?? DEFAULT_PRODUCER)],
      ["CreationDate", pdfAsciiString(stamp.value)],
      ["ModDate", pdfAsciiString(stamp.value)],
    ]),
  );

  return Result.ok({
    bytes: document.serialize({
      rootRef: catalogRef,
      infoRef,
      idHex: (body) =>
        createHash("sha256").update(body).digest("hex").toUpperCase(),
    }),
    substitutions,
    unencodable,
    unsupported,
  });
};
