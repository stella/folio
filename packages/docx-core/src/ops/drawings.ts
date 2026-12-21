/**
 * A drawing addressed by its unit in a paragraph: an inline and an anchored
 * drawing each take one unit of their paragraph, at any depth of inline
 * containers, so one offset finds either.
 */
import { panic } from "better-result";

import {
  type BlockContent,
  type CapturedMarkupKind,
  type Document,
  type DocxPackage,
  type DrawingContent,
  type Image,
  IMAGE_CAPTURED_MARKUP,
  IMAGE_MEDIA_FIELDS,
  type ParagraphContent,
  type ReaderCaptures,
} from "../model/document";
import { storyParagraphs } from "./blocks";
import { structurallyEqual } from "./equality";
import { cloneModel } from "./modelClone";
import {
  childrenOf,
  inlineWidth,
  isInlineContainer,
  runContentWidth,
  withChildren,
} from "./offsets";
import {
  packageStoryOf,
  paragraphTextBoxes,
  type StoryAddress,
} from "./stories";
import { OP_STORIES, type OpStory } from "./types";

/** What stands at one unit of a paragraph, as a drawing's image edit reads it. */
export type DrawingAtUnit =
  | { type: "absent" }
  /**
   * A drawing whose raw XML is written back whatever its image says: one kept
   * only as raw XML, or a capture carrying no fingerprint of the image.
   */
  | { type: "rawXmlOnly" }
  | { type: "editable"; image: Image };

/** Whether the image of `drawing` is what its save writes. */
const isEditable = (drawing: DrawingContent): boolean =>
  drawing.rawXmlMode === undefined &&
  (drawing.rawXml === undefined || drawing.rawImageFingerprint !== undefined);

type Visit = {
  readonly offset: number;
  readonly replacement: Image | undefined;
  seen: number;
  found: DrawingAtUnit | undefined;
};

/** `items` with the editable drawing at the visited unit holding the replacement. */
const visit = (
  items: readonly ParagraphContent[],
  state: Visit,
): readonly ParagraphContent[] => {
  const done = () => state.found !== undefined || state.seen > state.offset;
  const next = items.map((item): ParagraphContent => {
    if (done()) return item;
    if (item.type === "run") {
      const content = item.content.map((child) => {
        if (done()) return child;
        const width = runContentWidth(child);
        if (state.seen !== state.offset || width === 0) {
          state.seen += width;
          return child;
        }
        if (child.type !== "drawing") {
          state.found = { type: "absent" };
          return child;
        }
        if (!isEditable(child)) {
          state.found = { type: "rawXmlOnly" };
          return child;
        }
        state.found = { type: "editable", image: child.image };
        return state.replacement === undefined
          ? child
          : { ...child, image: cloneModel(state.replacement) };
      });
      return content.every((child, index) => child === item.content[index])
        ? item
        : { ...item, content };
    }
    if (isInlineContainer(item)) {
      const children = childrenOf(item);
      const rewritten = visit(children, state);
      return rewritten === children ? item : withChildren(item, rewritten);
    }
    state.seen += inlineWidth(item);
    return item;
  });
  return next.every((item, index) => item === items[index]) ? items : next;
};

/** The drawing at unit `offset` of a paragraph's content. */
export const drawingAtUnit = (
  content: readonly ParagraphContent[],
  offset: number,
): DrawingAtUnit => {
  const state: Visit = {
    offset,
    replacement: undefined,
    seen: 0,
    found: undefined,
  };
  visit(content, state);
  return state.found ?? { type: "absent" };
};

/**
 * Every editable drawing of a paragraph's content with its unit, in one pass:
 * each is the one {@link drawingAtUnit} finds at that unit.
 */
export const editableDrawings = (
  content: readonly ParagraphContent[],
): { offset: number; image: Image }[] => {
  const found: { offset: number; image: Image }[] = [];
  let seen = 0;
  const walk = (items: readonly ParagraphContent[]) => {
    for (const item of items) {
      if (item.type === "run") {
        for (const child of item.content) {
          const width = runContentWidth(child);
          if (width > 0 && child.type === "drawing" && isEditable(child))
            found.push({ offset: seen, image: child.image });
          seen += width;
        }
      } else if (isInlineContainer(item)) walk(childrenOf(item));
      else seen += inlineWidth(item);
    }
  };
  walk(content);
  return found;
};

type WithDrawingImageResult = {
  found: DrawingAtUnit;
  content: readonly ParagraphContent[];
};

/**
 * A paragraph's content with the editable drawing at unit `offset` holding
 * `image`, and what stood there; the content is unchanged unless that is an
 * editable drawing.
 */
export const withDrawingImage = (
  content: readonly ParagraphContent[],
  offset: number,
  image: Image,
): WithDrawingImageResult => {
  const state: Visit = {
    offset,
    replacement: image,
    seen: 0,
    found: undefined,
  };
  const next = visit(content, state);
  return { found: state.found ?? { type: "absent" }, content: next };
};

// ---------------------------------------------------------------------------
// Fields an image edit keeps
// ---------------------------------------------------------------------------

/**
 * The part a story's markup was read from: a header or footer is its own
 * part, and every footnote, every endnote shares one. A text box is read with
 * the story that draws it, and apply addresses an op inside one by the box.
 */
export const capturePartOf = (address: StoryAddress): string => {
  const story = packageStoryOf(address);
  if (story === OP_STORIES.MAIN) return OP_STORIES.MAIN;
  switch (story.kind) {
    case "header":
    case "footer":
      return `${story.kind}:${story.rId}`;
    case "footnote":
    case "endnote":
      return story.kind;
    default: {
      const unreachable: never = story;
      return unreachable;
    }
  }
};

const CAPTURED_MARKUP_KINDS = Object.keys(IMAGE_CAPTURED_MARKUP).filter(
  (kind): kind is CapturedMarkupKind =>
    Object.hasOwn(IMAGE_CAPTURED_MARKUP, kind),
);

/** Every image of a paragraph's content, at any depth of inline containers. */
const contentImages = (items: readonly ParagraphContent[]): Image[] =>
  items.flatMap((item) => {
    if (item.type === "run")
      return item.content.flatMap((child) =>
        child.type === "drawing" ? [child.image] : [],
      );
    return isInlineContainer(item) ? contentImages(childrenOf(item)) : [];
  });

/** Every image of a block tree, text boxes included. */
const blockImages = (blocks: readonly BlockContent[]): Image[] =>
  storyParagraphs({ content: [...blocks] }).flatMap(({ paragraph }) =>
    contentImages(paragraph.content).concat(
      paragraphTextBoxes(paragraph).flatMap(({ leaf }) =>
        blockImages(leaf.shape.textBody.content),
      ),
    ),
  );

/** The stories of a package a reader has read, before the package is built. */
export type ReadStories = {
  readonly [
    Field in "document" | "headers" | "footers" | "footnotes" | "endnotes"
  ]: DocxPackage[Field];
};

/** Each story of `read` with its blocks, in package order. */
const readStories = ({
  document,
  headers,
  footers,
  footnotes,
  endnotes,
}: ReadStories): [OpStory, readonly BlockContent[]][] => [
  [OP_STORIES.MAIN, document.content],
  ...[...(headers ?? [])].map(
    ([rId, { content }]): [OpStory, BlockContent[]] => [
      { kind: "header", rId },
      content,
    ],
  ),
  ...[...(footers ?? [])].map(
    ([rId, { content }]): [OpStory, BlockContent[]] => [
      { kind: "footer", rId },
      content,
    ],
  ),
  ...(footnotes ?? []).map(({ id, content }): [OpStory, BlockContent[]] => [
    { kind: "footnote", id },
    content,
  ]),
  ...(endnotes ?? []).map(({ id, content }): [OpStory, BlockContent[]] => [
    { kind: "endnote", id },
    content,
  ]),
];

/**
 * The markup of every image as read, by part and kind: what a reader builds
 * {@link DocxPackage.readerCaptures} from, once, with the package.
 */
export const readerCapturesOf = (read: ReadStories): ReaderCaptures => {
  const parts: Record<string, Record<CapturedMarkupKind, Set<string>>> = {};
  for (const [story, blocks] of readStories(read)) {
    const part = capturePartOf(story);
    const kinds = (parts[part] ??= {
      outline: new Set(),
      hlinkClick: new Set(),
      hlinkHover: new Set(),
      docPrExtension: new Set(),
    });
    for (const image of blockImages(blocks))
      for (const kind of CAPTURED_MARKUP_KINDS)
        for (const markup of IMAGE_CAPTURED_MARKUP[kind](image))
          kinds[kind].add(markup);
  }
  return Object.fromEntries(
    Object.entries(parts).map(([part, kinds]) => [
      part,
      {
        outline: [...kinds.outline],
        hlinkClick: [...kinds.hlinkClick],
        hlinkHover: [...kinds.hlinkHover],
        docPrExtension: [...kinds.docPrExtension],
      },
    ]),
  );
};

export type ImageEditCheck = {
  document: Document;
  /** As apply addresses it, a text box included. */
  story: StoryAddress;
  current: Image;
  next: Image;
};

/**
 * Whether an edit from `current` to `next` keeps what no command changes: the
 * media and identity fields, and captured markup, which `next` may drop, keep
 * or restore as the reader captured it in the same part, never author.
 */
export const keepsFixedImageFields = ({
  document,
  story,
  current,
  next,
}: ImageEditCheck): boolean => {
  if (
    IMAGE_MEDIA_FIELDS.some(
      (field) => !structurallyEqual(current[field], next[field]),
    )
  )
    return false;
  const part = capturePartOf(story);
  return CAPTURED_MARKUP_KINDS.every((kind) => {
    const held = IMAGE_CAPTURED_MARKUP[kind](current);
    return IMAGE_CAPTURED_MARKUP[kind](next).every(
      (markup) =>
        held.includes(markup) ||
        (readerCapturesIn(document)[part]?.[kind] ?? []).includes(markup),
    );
  });
};

/**
 * The captures a document's reader recorded. A package that states none was
 * built by a caller that skipped the reader and stated no empty map either;
 * admitting markup against it would differ from a peer that read the same
 * package, so that is a programmer's mistake, refused where it is found.
 */
export const readerCapturesIn = (document: {
  readonly package: { readonly readerCaptures?: ReaderCaptures };
}): ReaderCaptures =>
  document.package.readerCaptures ??
  panic(
    "A package built without its reader's captures cannot admit restored markup: build it with the reader, or state NO_READER_CAPTURES.",
  );
