/**
 * The attributes shared by every WordprocessingML range marker.
 *
 * `w:bookmarkStart`, `w:bookmarkEnd`, `w:commentRangeStart`,
 * `w:commentRangeEnd` and the four move-range markers are all `CT_MarkupRange`
 * or a derivation of it, but each used to read and write its own hand-picked
 * subset of the attribute set, so each lost a different part of it on save.
 * One reader and one writer per schema type is what keeps a marker from
 * quietly forgetting an attribute again.
 */

import type {
  BlockContent,
  BookmarkStart,
  DisplacedByCustomXml,
  MarkupRangeMarker,
  MoveFromRangeStart,
  PositionedMoveRangeMarker,
} from "../types/document";
import {
  parseCopyOriginAncestors,
  parseKeptCut,
} from "./reviewResolutionProvenance";
import {
  getAttribute,
  parseNumericAttribute,
  type XmlElement,
} from "./xmlParser";

/** ST_DisplacedByCustomXml. A value outside it is not a placement folio can honour. */
const DISPLACED_BY_CUSTOM_XML: ReadonlySet<string> =
  new Set<DisplacedByCustomXml>(["next", "prev"]);

const parseDisplacedByCustomXml = (
  node: XmlElement,
): DisplacedByCustomXml | undefined => {
  const value = getAttribute(node, "w", "displacedByCustomXml") ?? "";
  // SAFETY: membership in the set is membership in the union.
  return DISPLACED_BY_CUSTOM_XML.has(value)
    ? (value as DisplacedByCustomXml)
    : undefined;
};

export const parseMarkupRangeMarker = (node: XmlElement): MarkupRangeMarker => {
  const marker: MarkupRangeMarker = {
    id: parseNumericAttribute(node, "w", "id") ?? 0,
  };
  const displacedByCustomXml = parseDisplacedByCustomXml(node);
  if (displacedByCustomXml !== undefined) {
    marker.displacedByCustomXml = displacedByCustomXml;
  }
  return marker;
};

export const parseCopyOriginMarker = (
  node: XmlElement,
): Pick<BookmarkStart, "copyOriginAncestors"> => {
  const copyOriginAncestors = parseCopyOriginAncestors(node);
  return copyOriginAncestors === undefined ? {} : { copyOriginAncestors };
};

/**
 * The cut a kept marker stands in, as folio's review history records it.
 * Only a marker inside a paragraph stands in a cut, so only the inline
 * readers take it; a block marker never carries one.
 */
export const parseKeptCutMarker = (
  node: XmlElement,
): Pick<MarkupRangeMarker, "keptCut"> => {
  const keptCut = parseKeptCut(node);
  return keptCut === undefined ? {} : { keptCut };
};

export const parseBookmarkRangeMarker = (
  node: XmlElement,
): Omit<BookmarkStart, "type"> => {
  const marker: Omit<BookmarkStart, "type"> = {
    ...parseMarkupRangeMarker(node),
    ...parseCopyOriginMarker(node),
    name: getAttribute(node, "w", "name") ?? "",
  };
  const colFirst = parseNumericAttribute(node, "w", "colFirst");
  if (colFirst !== undefined) {
    marker.colFirst = colFirst;
  }
  const colLast = parseNumericAttribute(node, "w", "colLast");
  if (colLast !== undefined) {
    marker.colLast = colLast;
  }
  return marker;
};

/**
 * `w:author` is required on `CT_MoveBookmark`, so an absent one takes the same
 * `Unknown` fallback a tracked change takes rather than leaving the saved
 * package short of an attribute the schema demands. `w:date` is required too,
 * but inventing a timestamp would state a fact about the document that is not
 * true, so an absent date stays absent.
 */
export const parseMoveBookmarkMarker = (
  node: XmlElement,
): Omit<MoveFromRangeStart, "type"> => {
  const author = (getAttribute(node, "w", "author") ?? "").trim();
  const marker: Omit<MoveFromRangeStart, "type"> = {
    ...parseBookmarkRangeMarker(node),
    author: author.length > 0 ? author : "Unknown",
  };
  const date = (getAttribute(node, "w", "date") ?? "").trim();
  if (date.length > 0) {
    marker.date = date;
  }
  return marker;
};

export const parseNativeMoveRange = (
  node: XmlElement,
  type: PositionedMoveRangeMarker["marker"]["type"],
): PositionedMoveRangeMarker["marker"] =>
  type === "moveFromRangeStart" || type === "moveToRangeStart"
    ? { type, ...parseMoveBookmarkMarker(node) }
    : { type, ...parseMarkupRangeMarker(node), ...parseCopyOriginMarker(node) };

/**
 * A move's range markers between blocks, as every block container reads them.
 * They are typed blocks, not captured bytes, so the passes that pair a start
 * with its end can see both halves wherever a container holds them.
 */
type BlockMoveRangeMarkerHandler = (
  child: XmlElement,
  walk: { modelled: BlockContent[] },
) => void;

/** Spelled out, so its declaration reads the same on every build. */
type BlockMoveRangeMarkerHandlers = {
  readonly moveFromRangeStart: BlockMoveRangeMarkerHandler;
  readonly moveFromRangeEnd: BlockMoveRangeMarkerHandler;
  readonly moveToRangeStart: BlockMoveRangeMarkerHandler;
  readonly moveToRangeEnd: BlockMoveRangeMarkerHandler;
};

export const BLOCK_MOVE_RANGE_MARKER_HANDLERS: BlockMoveRangeMarkerHandlers = {
  moveFromRangeStart: (
    child: XmlElement,
    { modelled }: { modelled: BlockContent[] },
  ): void => {
    modelled.push(parseNativeMoveRange(child, "moveFromRangeStart"));
  },
  moveFromRangeEnd: (
    child: XmlElement,
    { modelled }: { modelled: BlockContent[] },
  ): void => {
    modelled.push(parseNativeMoveRange(child, "moveFromRangeEnd"));
  },
  moveToRangeStart: (
    child: XmlElement,
    { modelled }: { modelled: BlockContent[] },
  ): void => {
    modelled.push(parseNativeMoveRange(child, "moveToRangeStart"));
  },
  moveToRangeEnd: (
    child: XmlElement,
    { modelled }: { modelled: BlockContent[] },
  ): void => {
    modelled.push(parseNativeMoveRange(child, "moveToRangeEnd"));
  },
};

type BlockCommentRangeMarkerHandler = (
  child: XmlElement,
  walk: { modelled: BlockContent[] },
) => void;

/**
 * A comment's range markers between blocks, as every block container reads
 * them: beside a content control (`w:displacedByCustomXml`) or between two
 * paragraphs. Typed blocks, as move range and bookmark markers are, so every
 * reader that pairs a comment's start with its end sees both halves.
 */
type BlockCommentRangeMarkerHandlers = {
  readonly commentRangeStart: BlockCommentRangeMarkerHandler;
  readonly commentRangeEnd: BlockCommentRangeMarkerHandler;
};

export const BLOCK_COMMENT_RANGE_MARKER_HANDLERS: BlockCommentRangeMarkerHandlers =
  {
    commentRangeStart: (
      child: XmlElement,
      { modelled }: { modelled: BlockContent[] },
    ): void => {
      modelled.push({
        type: "commentRangeStart",
        ...parseMarkupRangeMarker(child),
      });
    },
    commentRangeEnd: (
      child: XmlElement,
      { modelled }: { modelled: BlockContent[] },
    ): void => {
      modelled.push({
        type: "commentRangeEnd",
        ...parseMarkupRangeMarker(child),
      });
    },
  };
