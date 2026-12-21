/**
 * The identity of a block's content: what a snapshot anchor records
 * (`contentHash`), what a caller echoes back (`precondition.blockContentHash`),
 * and what an engine compares both against before it writes.
 *
 * Content is what a reader can create and would lose when the block is deleted
 * or rewritten. Formatting is not: deleting text the caller saw takes its bold
 * with it, and nothing unseen is lost. Each inline node and mark the schema
 * holds is classified below against that rule; a test binds both records to
 * the schema, so a new node or mark cannot go unclassified.
 *
 * The hash reads the block as it is saved, suggestions included: a pending
 * insertion or deletion is someone's work too, and the text a pending deletion
 * holds is still there to lose. A suggestion reads by its kind only; its
 * author, date and id are bookkeeping. Comment, note and bookmark ids are read
 * by their order of first appearance in the block, since a save renumbers
 * them.
 */
import { panic } from "better-result";
import type { Mark, Node as PMNode } from "prosemirror-model";

import {
  expectFieldAttrs,
  expectSdtAttrs,
  expectTrackedChangeMarkAttrs,
} from "../prosemirror/attrs";
import { expectBookmarkBoundaryAttrs } from "../prosemirror/bookmarkBoundaryAttrs";
import { expectCommentRangeBoundaryAttrs } from "../prosemirror/commentRangeBoundaryAttrs";
import { expectCommentReferenceAttrs } from "../prosemirror/commentReferenceAttrs";
import type { BookmarkBoundaryAttrs } from "../prosemirror/schema/nodes";
import { contentHash128 } from "../utils/contentHash128";

const CONTENT = "content";
const NOT_CONTENT = "notContent";
type Classification = typeof CONTENT | typeof NOT_CONTENT;

/** Every inline node of the schema, content or not, with why when not. */
export const INLINE_NODE_CONTENT: Readonly<Record<string, Classification>> = {
  text: CONTENT,
  tab: CONTENT,
  hardBreak: CONTENT,
  symbol: CONTENT,
  preservedXml: CONTENT,
  image: CONTENT,
  shape: CONTENT,
  math: CONTENT,
  field: CONTENT,
  structuredField: CONTENT,
  sdt: CONTENT,
  pageBreakRun: CONTENT,
  // The box's own paragraphs are blocks with their own hashes; the anchor is
  // what this block holds of it.
  textBoxAnchor: CONTENT,
  // A comment anchored here, and the text it covers, are someone's work.
  commentReference: CONTENT,
  commentRangeBoundary: CONTENT,
  // Cross-references and fields point at a named bookmark.
  bookmarkBoundary: CONTENT,
  // A note's own number in the note's story: its reference places it.
  noteMarker: NOT_CONTENT,
  // The tracked move's text already carries the change.
  moveRangeBoundary: NOT_CONTENT,
  // Re-derived by the engine from the comment or move it anchors.
  rangeAnchor: NOT_CONTENT,
  // A cache of where layout last broke the page.
  renderedPageBreak: NOT_CONTENT,
} as const;

/** Every mark of the schema, content or not, with why when not. */
export const MARK_CONTENT: Readonly<Record<string, Classification>> = {
  insertion: CONTENT,
  deletion: CONTENT,
  comment: CONTENT,
  // The note goes with its reference.
  footnoteRef: CONTENT,
  // Where the text points is not in the text the caller read.
  hyperlink: CONTENT,
  // Formatting: it goes with the text it formats.
  bold: NOT_CONTENT,
  italic: NOT_CONTENT,
  underline: NOT_CONTENT,
  strike: NOT_CONTENT,
  textColor: NOT_CONTENT,
  runShading: NOT_CONTENT,
  highlight: NOT_CONTENT,
  fontSize: NOT_CONTENT,
  fontFamily: NOT_CONTENT,
  language: NOT_CONTENT,
  superscript: NOT_CONTENT,
  subscript: NOT_CONTENT,
  allCaps: NOT_CONTENT,
  smallCaps: NOT_CONTENT,
  characterSpacing: NOT_CONTENT,
  emboss: NOT_CONTENT,
  imprint: NOT_CONTENT,
  hidden: NOT_CONTENT,
  textShadow: NOT_CONTENT,
  emphasisMark: NOT_CONTENT,
  textOutline: NOT_CONTENT,
  rtl: NOT_CONTENT,
  textEffect: NOT_CONTENT,
  runFormattingOverride: NOT_CONTENT,
  characterStyle: NOT_CONTENT,
  // A tracked formatting change: formatting.
  runPropertyChange: NOT_CONTENT,
  // Which source element spelled a hyphen the text already holds.
  hyphenElement: NOT_CONTENT,
  // Hyperlink nesting the hyperlink mark already names.
  inlineWrapper: NOT_CONTENT,
  // Which source run the text came from.
  runIdentity: NOT_CONTENT,
} as const;

const NODE_CLASSES = new Map<string, Classification>(
  Object.entries(INLINE_NODE_CONTENT),
);
const MARK_CLASSES = new Map<string, Classification>(
  Object.entries(MARK_CONTENT),
);

/** A node or mark the records do not name is a schema change left unclassified. */
const classOf = (
  classes: ReadonlyMap<string, Classification>,
  name: string,
): Classification =>
  classes.get(name) ??
  panic(`The block content hash does not classify ${JSON.stringify(name)}.`);

/** Ids read by their order of first appearance, per kind. */
const createOrdinals = () => {
  const seen = new Map<string, number>();
  return (kind: string, id: number | string): number => {
    const key = `${kind}:${String(id)}`;
    const known = seen.get(key);
    if (known !== undefined) return known;
    const next = seen.size;
    seen.set(key, next);
    return next;
  };
};
type Ordinals = ReturnType<typeof createOrdinals>;

const markToken = (mark: Mark, ordinal: Ordinals): unknown => {
  const name = mark.type.name;
  switch (name) {
    case "insertion":
    case "deletion": {
      const attrs = expectTrackedChangeMarkAttrs(mark);
      return [
        name,
        attrs.moveKind ?? null,
        (attrs._docxCommentRangeBoundaries ?? []).map(({ type, commentId }) => [
          type,
          ordinal("comment", commentId),
        ]),
      ];
    }
    case "comment":
      return [
        name,
        ordinal("comment", Number(mark.attrs["commentId"])),
        mark.attrs["point"] === true,
      ];
    case "footnoteRef":
      return [
        name,
        mark.attrs["noteType"] === "endnote" ? "endnote" : "footnote",
        ordinal("note", String(mark.attrs["id"])),
      ];
    case "hyperlink":
      return [
        name,
        mark.attrs["href"] ?? null,
        mark.attrs["anchor"] ?? null,
        mark.attrs["docLocation"] ?? null,
      ];
    default:
      return null;
  }
};

const contentMarks = (node: PMNode, ordinal: Ordinals): unknown[] =>
  node.marks
    .filter((mark) => classOf(MARK_CLASSES, mark.type.name) === CONTENT)
    .map((mark) => markToken(mark, ordinal));

/** A bookmark boundary; its ordinal pairs an end with its start. */
const bookmarkToken = (
  bookmark: BookmarkBoundaryAttrs,
  ordinal: Ordinals,
): unknown =>
  bookmark.type === "start"
    ? ["bookmark", "start", bookmark.name, ordinal("bookmark", bookmark.id)]
    : ["bookmark", "end", ordinal("bookmark", bookmark.id)];

/** The content an atom holds, apart from its marks. */
const atomToken = (node: PMNode, ordinal: Ordinals): unknown => {
  const name = node.type.name;
  const attrs = node.attrs;
  switch (name) {
    case "tab":
      return [name, attrs["positional"] ?? null];
    case "hardBreak":
      return [name, attrs["breakType"] ?? null];
    case "symbol":
      return [name, attrs["font"] ?? null, attrs["char"] ?? null];
    case "preservedXml":
      return [name, attrs["xml"] ?? null];
    case "image":
      return [
        name,
        contentHash128(String(attrs["src"] ?? "")),
        attrs["alt"] ?? null,
        attrs["title"] ?? null,
        attrs["decorative"] ?? null,
        attrs["hlinkHref"] ?? null,
      ];
    case "shape":
      return [
        name,
        attrs["shapeType"] ?? null,
        attrs["alt"] ?? null,
        attrs["title"] ?? null,
      ];
    case "math":
      return [name, attrs["ommlXml"] ?? null];
    case "field":
    case "structuredField": {
      const field = expectFieldAttrs(node);
      return [
        name,
        field.fieldType,
        field.instruction,
        name === "field" ? field.displayText : null,
        field.fieldKind === "complex" ? (field.formFieldDataXml ?? null) : null,
      ];
    }
    case "sdt": {
      // Its lock is a permission the apply enforces, not content: a control
      // another producer locks reads the same.
      const sdt = expectSdtAttrs(node);
      return [
        name,
        sdt.sdtType,
        sdt.alias ?? null,
        sdt.tag ?? null,
        sdt.checked ?? null,
        sdt.dateValueISO ?? null,
        sdt.listItems ?? null,
        sdt.dropdownLastValue ?? null,
      ];
    }
    case "pageBreakRun":
      return [name];
    case "textBoxAnchor":
      return [name];
    case "commentReference":
      return [
        name,
        ordinal("comment", expectCommentReferenceAttrs(node).commentId),
      ];
    case "commentRangeBoundary": {
      const { marker } = expectCommentRangeBoundaryAttrs(node);
      return [marker.type, ordinal("comment", marker.id)];
    }
    case "bookmarkBoundary": {
      const bookmark = expectBookmarkBoundaryAttrs(node);
      return bookmarkToken(bookmark, ordinal);
    }
    default:
      return [name];
  }
};

/**
 * The editing bookmark `_GoBack`, which editors keep to mark the last edit and
 * nothing points at.
 */
const EDITING_BOOKMARK = "_GoBack";

/**
 * The ids of a story's editing bookmarks. A file can open one in one
 * paragraph and close it in another, so a paragraph alone cannot tell its
 * ends apart: the hash skips every boundary whose id the story gives
 * `_GoBack`, wherever it sits.
 */
export type EditingBookmarks = ReadonlySet<number>;

const editingBookmarksCache = new WeakMap<PMNode, EditingBookmarks>();

/**
 * `node`'s id when it opens an editing bookmark, inside a paragraph or between
 * blocks, where a save often puts it when the edit spanned whole blocks.
 */
export const editingBookmarkIdOf = (node: PMNode): number | undefined => {
  if (
    node.type.name !== "bookmarkBoundary" &&
    node.type.name !== "blockBookmarkBoundary"
  )
    return undefined;
  const bookmark = expectBookmarkBoundaryAttrs(node);
  return bookmark.type === "start" && bookmark.name === EDITING_BOOKMARK
    ? bookmark.id
    : undefined;
};

/**
 * Adds the editing bookmarks under `subtree` to `ids`, for a walk that
 * collects a story's set as it goes rather than in a pass of its own.
 */
export const collectEditingBookmarks = (
  subtree: PMNode,
  ids: Set<number>,
): void =>
  subtree.descendants((node) => {
    const id = editingBookmarkIdOf(node);
    if (id !== undefined) ids.add(id);
  });

/** `story`'s editing bookmark ids; `story` is the document a paragraph is read in. */
export const editingBookmarksOf = (story: PMNode): EditingBookmarks => {
  const cached = editingBookmarksCache.get(story);
  if (cached !== undefined) return cached;
  const ids = new Set<number>();
  collectEditingBookmarks(story, ids);
  editingBookmarksCache.set(story, ids);
  return ids;
};

const isNoteReference = (mark: Mark): boolean =>
  mark.type.name === "footnoteRef";

/** The named bookmarks a paragraph carries as an attribute, `_GoBack` aside. */
const paragraphBookmarks = (
  paragraph: PMNode,
): { id: number; name: string }[] => {
  const bookmarks: unknown = paragraph.attrs["bookmarks"];
  if (!Array.isArray(bookmarks)) return [];
  return bookmarks.flatMap((bookmark: unknown) =>
    typeof bookmark === "object" &&
    bookmark !== null &&
    "id" in bookmark &&
    typeof bookmark.id === "number" &&
    "name" in bookmark &&
    typeof bookmark.name === "string" &&
    bookmark.name !== EDITING_BOOKMARK
      ? [{ id: bookmark.id, name: bookmark.name }]
      : [],
  );
};

/** The paragraph mark's suggestion, if any: someone's proposed join or split. */
const markSuggestion = (paragraph: PMNode): unknown => {
  const mark: unknown = paragraph.attrs["pPrMark"];
  if (typeof mark !== "object" || mark === null) return null;
  const kind = "kind" in mark ? mark.kind : null;
  const deletion = "deletion" in mark && mark.deletion != null;
  return [kind ?? null, deletion];
};

/**
 * `paragraph`'s content hash: 128 bits as 32 lowercase hexadecimal digits
 * (`contentHash128`). It tells a stale read from a current one; it is not a
 * digest and guards nothing against a party that can craft content.
 */
export const blockContentHash = (
  paragraph: PMNode,
  editingBookmarks: EditingBookmarks,
): string => {
  const ordinal = createOrdinals();
  const tokens: unknown[] = [["paragraphMark", markSuggestion(paragraph)]];
  // Adjacent text with the same content marks is one segment, however
  // formatting split it into nodes.
  let text = "";
  let textMarks = "";
  const flush = () => {
    if (text !== "") tokens.push(["text", textMarks, text]);
    text = "";
    textMarks = "";
  };
  const isEditingBookmark = (node: PMNode): boolean => {
    if (node.type.name !== "bookmarkBoundary") return false;
    const bookmark = expectBookmarkBoundaryAttrs(node);
    return (
      editingBookmarks.has(bookmark.id) ||
      (bookmark.type === "start" && bookmark.name === EDITING_BOOKMARK)
    );
  };
  const walk = (parent: PMNode) =>
    parent.forEach((node) => {
      if (classOf(NODE_CLASSES, node.type.name) !== CONTENT) return;
      // A note reference reads as the note it places, not the number a
      // save may give it.
      if (node.isText && !node.marks.some(isNoteReference)) {
        const marks = JSON.stringify(contentMarks(node, ordinal));
        if (marks !== textMarks) flush();
        textMarks = marks;
        text += node.text ?? "";
        return;
      }
      if (isEditingBookmark(node)) return;
      flush();
      tokens.push([
        node.isText ? ["noteReference"] : atomToken(node, ordinal),
        contentMarks(node, ordinal),
      ]);
      if (node.isLeaf) return;
      // A field result or a control's runs, then where it closes.
      walk(node);
      flush();
      tokens.push(["close", node.type.name]);
    });
  // A bookmark with no end in the paragraph rides on the paragraph and saves
  // around its content; it reads as the boundaries a reopen gives it.
  const carried = paragraphBookmarks(paragraph);
  for (const { id, name } of carried)
    tokens.push([bookmarkToken({ type: "start", id, name }, ordinal), []]);
  walk(paragraph);
  flush();
  for (const { id } of carried)
    tokens.push([bookmarkToken({ type: "end", id }, ordinal), []]);
  return contentHash128(JSON.stringify(tokens));
};
