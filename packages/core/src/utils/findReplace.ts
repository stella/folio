import { panic } from "better-result";

import {
  documentStories,
  type OpStory,
  sameStory,
  storyBody,
} from "@stll/docx-core/ops";

import { parseFieldType } from "../docx/fieldParser";
import type { DisplayMode } from "../managers/EditorModeManager";
import { HYPHEN_TEXT_CARRIERS } from "../prosemirror/conversion/hyphenTextCarriers";
import { isTableCellRetainedInReviewView } from "../prosemirror/tableCellRevisionVisibility";
import type {
  BlockContent,
  Hyperlink,
  Paragraph,
  ParagraphContent,
  Run,
  Shape,
  Table,
  TableCell,
  TableRow,
  TableStructuralChangeInfo,
} from "../types/content";
import type { Comment, Document } from "../types/document";
import { itemBefore } from "./listItems";
import { decodeOoxmlSymbolCharacter } from "./ooxmlSymbol";

export type ReplaceEligibility =
  | { status: "allowed" }
  | {
      status: "blocked";
      reason:
        "field-result" | "atomic-content" | "hidden-content" | "non-body-story";
    };

export type ReplaceAllSummary = { replacedCount: number; skippedCount: number };

type ParagraphFindMatch = {
  paragraphIndex: number;
  contentIndex: number;
  replacement: ReplaceEligibility;
  startOffset: number;
  endOffset: number;
  text: string;
  /** Authored editor range when the match was found in a resolved markup view. */
  authoredRange?: {
    from: number;
    to: number;
    /** Navigation anchors inside the logical match, excluded from decorations. */
    excludedRanges?: { from: number; to: number }[];
    /** Character subranges inside source atoms, whose text exceeds their editor size. */
    atomicTextRanges?: {
      from: number;
      to: number;
      startOffset: number;
      endOffset: number;
    }[];
  };
};

export type FindMatch = ParagraphFindMatch &
  (
    | {
        /** Package story; omitted only by paragraph-local search. */
        story?: OpStory;
        textBoxIndex?: never;
        anchorParagraphIndex?: never;
        commentId?: never;
      }
    | {
        story: OpStory;
        /** Zero-based authored shape text-body index within the package story. */
        textBoxIndex: number;
        /** Parent-story paragraph containing the outer shape anchor. */
        anchorParagraphIndex: number;
        commentId?: never;
      }
    | {
        story: "main";
        /** Comment sidebar address; present only for opt-in comment searching. */
        commentId: number;
        textBoxIndex?: never;
        anchorParagraphIndex?: never;
      }
  );

/** One replacement policy for every host; searchability does not imply editability. */
export const replaceEligibility = (
  match: Pick<
    FindMatch,
    "story" | "textBoxIndex" | "commentId" | "replacement"
  >,
): ReplaceEligibility => {
  if (
    (match.story !== undefined && match.story !== "main") ||
    match.textBoxIndex !== undefined ||
    match.commentId !== undefined
  )
    return { status: "blocked", reason: "non-body-story" };
  return match.replacement;
};

export type FindOptions = {
  matchCase: boolean;
  matchWholeWord: boolean;
  useRegex?: boolean;
  displayMode?: DisplayMode;
  includeComments?: boolean;
};

export type FindResult = {
  matches: FindMatch[];
  totalCount: number;
  currentIndex: number;
};

/** Reusable per-session search cache passed via `FindSearchContext`. */
export type FindDocumentCache = {
  clear: () => void;
};

/** Rendering eligibility supplied by the view; matching remains owned here. */
export type FindSearchContext = {
  renderedStories?: readonly OpStory[];
  /** Optional session cache to reuse matches for unchanged blocks across edits. */
  cache?: FindDocumentCache;
};

const NON_BODY_REPLACEMENT_BLOCKED: ReplaceEligibility = {
  status: "blocked",
  reason: "non-body-story",
};

type RelativeBlockMatch =
  | (Omit<ParagraphFindMatch, "paragraphIndex"> & {
      paragraphOffset: number;
      textBoxOffset?: never;
      anchorParagraphOffset?: never;
    })
  | (Omit<ParagraphFindMatch, "paragraphIndex"> & {
      shapeParagraphIndex: number;
      textBoxOffset: number;
      anchorParagraphOffset: number;
      paragraphOffset?: never;
    });

type CachedBlockSearch = {
  paragraphCount: number;
  textBoxCount: number;
  matches: readonly RelativeBlockMatch[];
  lastStory?: OpStory;
  lastBaseParagraphIndex: number;
  lastBaseTextBoxIndex: number;
  lastMatches?: readonly (FindMatch & { story: OpStory })[];
};

type CachedStorySearch = {
  story: OpStory;
  matches: readonly (FindMatch & { story: OpStory })[];
};

type CachedCommentSearch = {
  commentId: number;
  matches: readonly (FindMatch & { story: OpStory })[];
};

type FindDocumentCacheState = {
  queryKey: string | null;
  blocks: WeakMap<BlockContent, CachedBlockSearch>;
  stories: WeakMap<readonly BlockContent[], CachedStorySearch>;
  comments: WeakMap<Comment, CachedCommentSearch>;
};

const findDocumentCacheStates = new WeakMap<
  FindDocumentCache,
  FindDocumentCacheState
>();

const createEmptyFindCacheState = (): FindDocumentCacheState => ({
  queryKey: null,
  blocks: new WeakMap(),
  stories: new WeakMap(),
  comments: new WeakMap(),
});

/** Create a session-scoped cache that reuses matches for unchanged blocks across edits. */
export const createFindDocumentCache = (): FindDocumentCache => {
  const state = createEmptyFindCacheState();
  const cache: FindDocumentCache = {
    clear: () => {
      state.queryKey = null;
      state.blocks = new WeakMap();
      state.stories = new WeakMap();
      state.comments = new WeakMap();
    },
  };
  findDocumentCacheStates.set(cache, state);
  return cache;
};

const syncFindDocumentCache = (
  cache: FindDocumentCache | undefined,
  searchText: string,
  options: FindOptions,
): FindDocumentCacheState | undefined => {
  if (!cache) return undefined;
  const state = findDocumentCacheStates.get(cache);
  if (!state) return undefined;
  const queryKey = JSON.stringify([
    searchText,
    options.matchCase,
    options.matchWholeWord,
    options.useRegex ?? false,
    options.displayMode ?? "all-markup",
  ]);
  if (state.queryKey !== queryKey) {
    state.queryKey = queryKey;
    state.blocks = new WeakMap();
    state.stories = new WeakMap();
    state.comments = new WeakMap();
  }
  return state;
};

export const createDefaultFindOptions = (): FindOptions => ({
  matchCase: false,
  matchWholeWord: false,
  useRegex: false,
});

export const escapeRegexString = (value: string): string =>
  value.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

export const createSearchPattern = (
  searchText: string,
  options: FindOptions,
): RegExp | null => {
  if (!searchText) {
    return null;
  }

  try {
    const source = options.useRegex
      ? searchText
      : escapeRegexString(searchText);
    const pattern = options.matchWholeWord ? `\\b(?:${source})\\b` : source;
    return new RegExp(pattern, options.matchCase ? "gu" : "giu");
  } catch {
    return null;
  }
};

const findAllMatchesWithPattern = (
  content: string,
  pattern: RegExp,
): Array<{ start: number; end: number }> => {
  if (!content) {
    return [];
  }
  pattern.lastIndex = 0;

  const matches: Array<{ start: number; end: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(content)) !== null) {
    if (match[0].length === 0) {
      const codePoint = content.codePointAt(pattern.lastIndex);
      pattern.lastIndex +=
        codePoint !== undefined && codePoint > 0xffff ? 2 : 1;
      continue;
    }
    matches.push({ start: match.index, end: match.index + match[0].length });
  }
  return matches;
};

export const findAllMatches = (
  content: string,
  searchText: string,
  options: FindOptions,
): Array<{ start: number; end: number }> => {
  if (!content || !searchText) {
    return [];
  }
  const pattern = createSearchPattern(searchText, options);
  if (!pattern) return [];
  return findAllMatchesWithPattern(content, pattern);
};

const searchSingleTopLevelBlock = (
  block: BlockContent,
  pattern: RegExp,
  options: FindOptions,
): CachedBlockSearch => {
  let paragraphCount = 0;
  let textBoxCount = 0;
  const relativeMatches: RelativeBlockMatch[] = [];

  const searchBlocks = (
    items: readonly BlockContent[],
    shapeAddress?: {
      textBoxOffset: number;
      anchorParagraphOffset: number;
    },
    visible = true,
  ): void => {
    forEachParagraph(
      items,
      (paragraph, paragraphIndex, structureVisible) => {
        if (shapeAddress === undefined) {
          paragraphCount = paragraphIndex + 1;
        }
        const paragraphVisible = visible && structureVisible;
        if (paragraphVisible) {
          for (const match of findInParagraphWithPattern(
            paragraph,
            pattern,
            options,
            paragraphIndex,
          )) {
            if (shapeAddress) {
              relativeMatches.push({
                contentIndex: match.contentIndex,
                replacement: match.replacement,
                startOffset: match.startOffset,
                endOffset: match.endOffset,
                text: match.text,
                shapeParagraphIndex: match.paragraphIndex,
                textBoxOffset: shapeAddress.textBoxOffset,
                anchorParagraphOffset: shapeAddress.anchorParagraphOffset,
              });
            } else {
              relativeMatches.push({
                contentIndex: match.contentIndex,
                replacement: match.replacement,
                startOffset: match.startOffset,
                endOffset: match.endOffset,
                text: match.text,
                paragraphOffset: match.paragraphIndex,
              });
            }
          }
        }
        for (const { shape, visible: shapeVisible } of paragraphShapes(
          paragraph.content,
          options.displayMode,
        )) {
          if (!shape.textBody) continue;
          searchBlocks(
            shape.textBody.content,
            {
              textBoxOffset: textBoxCount++,
              anchorParagraphOffset:
                shapeAddress?.anchorParagraphOffset ?? paragraphIndex,
            },
            paragraphVisible && shapeVisible,
          );
        }
      },
      options.displayMode,
    );
  };

  searchBlocks([block]);
  return {
    paragraphCount,
    textBoxCount,
    matches: relativeMatches,
    lastBaseParagraphIndex: -1,
    lastBaseTextBoxIndex: -1,
  };
};

const materializeBlockMatches = (
  entry: CachedBlockSearch,
  story: OpStory,
  baseParagraphIndex: number,
  baseTextBoxIndex: number,
): readonly (FindMatch & { story: OpStory })[] => {
  if (entry.matches.length === 0) {
    return [];
  }
  if (
    entry.lastMatches !== undefined &&
    entry.lastBaseParagraphIndex === baseParagraphIndex &&
    entry.lastBaseTextBoxIndex === baseTextBoxIndex &&
    entry.lastStory !== undefined &&
    sameStory(entry.lastStory, story)
  ) {
    return entry.lastMatches;
  }
  const materialized: Array<FindMatch & { story: OpStory }> = [];
  for (const match of entry.matches) {
    if (match.textBoxOffset !== undefined) {
      materialized.push({
        paragraphIndex: match.shapeParagraphIndex,
        contentIndex: match.contentIndex,
        replacement: NON_BODY_REPLACEMENT_BLOCKED,
        startOffset: match.startOffset,
        endOffset: match.endOffset,
        text: match.text,
        story,
        textBoxIndex: baseTextBoxIndex + match.textBoxOffset,
        anchorParagraphIndex: baseParagraphIndex + match.anchorParagraphOffset,
      });
    } else {
      materialized.push({
        paragraphIndex: baseParagraphIndex + match.paragraphOffset,
        contentIndex: match.contentIndex,
        replacement:
          story === "main" ? match.replacement : NON_BODY_REPLACEMENT_BLOCKED,
        startOffset: match.startOffset,
        endOffset: match.endOffset,
        text: match.text,
        story,
      });
    }
  }
  entry.lastStory = story;
  entry.lastBaseParagraphIndex = baseParagraphIndex;
  entry.lastBaseTextBoxIndex = baseTextBoxIndex;
  entry.lastMatches = materialized;
  return materialized;
};

export const findInDocument = (
  document: Document | null | undefined,
  searchText: string,
  options: FindOptions,
  context?: FindSearchContext,
): Array<FindMatch & { story: OpStory }> => {
  if (!document || !searchText) {
    return [];
  }
  const body = document.package.document;
  if (!isRecord(body) || !Array.isArray(body.content)) {
    return [];
  }
  const pattern = createSearchPattern(searchText, options);
  if (!pattern) {
    return [];
  }

  const cacheState = syncFindDocumentCache(context?.cache, searchText, options);
  const matches: Array<FindMatch & { story: OpStory }> = [];
  // One package part contributes one story, even when rendered on many pages.
  // Main, headers, footers, footnotes, endnotes, then opt-in comments;
  // variants follow section references default/first/even. Shape text follows
  // its anchor paragraph, tables use row/cell order.
  for (const story of orderedSearchStories(document)) {
    if (
      story !== "main" &&
      (story.kind === "header" || story.kind === "footer") &&
      context?.renderedStories &&
      !context.renderedStories.some((rendered) => sameStory(rendered, story))
    )
      continue;
    const blocks = storyBody(document, story).content;
    if (
      story !== "main" &&
      (story.kind === "footnote" || story.kind === "endnote")
    ) {
      const notes =
        story.kind === "footnote"
          ? document.package.footnotes
          : document.package.endnotes;
      const noteType = notes?.find(({ id }) => id === story.id)?.noteType;
      if (noteType && noteType !== "normal") continue;
    }
    const cachedStory = cacheState?.stories.get(blocks);
    if (cachedStory !== undefined && sameStory(cachedStory.story, story)) {
      for (const match of cachedStory.matches) {
        matches.push(match);
      }
      continue;
    }
    const storyMatches: Array<FindMatch & { story: OpStory }> = [];
    let baseParagraphIndex = 0;
    let baseTextBoxIndex = 0;
    for (const block of blocks) {
      let entry = cacheState?.blocks.get(block);
      if (entry === undefined) {
        entry = searchSingleTopLevelBlock(block, pattern, options);
        cacheState?.blocks.set(block, entry);
      }
      for (const match of materializeBlockMatches(
        entry,
        story,
        baseParagraphIndex,
        baseTextBoxIndex,
      )) {
        storyMatches.push(match);
        matches.push(match);
      }
      baseParagraphIndex += entry.paragraphCount;
      baseTextBoxIndex += entry.textBoxCount;
    }
    cacheState?.stories.set(blocks, { story, matches: storyMatches });
  }
  if (options.includeComments) {
    const commentOptions: FindOptions = {
      ...options,
      displayMode: "all-markup",
    };
    for (const comment of document.package.document.comments ?? []) {
      const cachedComment = cacheState?.comments.get(comment);
      if (
        cachedComment !== undefined &&
        cachedComment.commentId === comment.id
      ) {
        for (const match of cachedComment.matches) {
          matches.push(match);
        }
        continue;
      }
      const commentMatches: Array<FindMatch & { story: OpStory }> = [];
      forEachParagraph(
        comment.content,
        (paragraph, paragraphIndex, visible) => {
          if (!visible) return;
          for (const match of findInParagraphWithPattern(
            paragraph,
            pattern,
            commentOptions,
            paragraphIndex,
          )) {
            const commentMatch: FindMatch & { story: OpStory } = {
              ...match,
              replacement: NON_BODY_REPLACEMENT_BLOCKED,
              story: "main",
              commentId: comment.id,
            };
            commentMatches.push(commentMatch);
            matches.push(commentMatch);
          }
        },
      );
      cacheState?.comments.set(comment, {
        commentId: comment.id,
        matches: commentMatches,
      });
    }
  }
  return matches;
};

const orderedSearchStories = (document: Document): OpStory[] => {
  const stories = documentStories(document);
  const ordered: OpStory[] = ["main"];
  const seen = new Set<string>();
  for (const kind of ["header", "footer"] as const) {
    const add = (rId: string): void => {
      const key = `${kind}:${rId}`;
      const parts =
        kind === "header" ? document.package.headers : document.package.footers;
      if (seen.has(key) || !parts?.has(rId)) return;
      seen.add(key);
      ordered.push({ kind, rId });
    };
    for (const section of document.package.document.sections ?? []) {
      const refs =
        kind === "header"
          ? section.properties.headerReferences
          : section.properties.footerReferences;
      for (const variant of ["default", "first", "even"] as const) {
        for (const ref of refs ?? []) {
          if (ref.type === variant) add(ref.rId);
        }
      }
    }
    for (const story of stories) {
      if (story !== "main" && story.kind === kind) add(story.rId);
    }
  }
  for (const story of stories) {
    if (
      story !== "main" &&
      (story.kind === "footnote" || story.kind === "endnote")
    )
      ordered.push(story);
  }
  return ordered;
};

const isHiddenRevision = (
  type: ParagraphContent["type"],
  mode: DisplayMode | undefined,
): boolean => {
  if (mode === "original") return type === "insertion" || type === "moveTo";
  if (mode === "no-markup" || mode === "simple-markup")
    return type === "deletion" || type === "moveFrom";
  return false;
};

const paragraphShapes = (
  content: readonly ParagraphContent[],
  mode: DisplayMode | undefined,
) => {
  const shapes: Array<{ shape: Shape; visible: boolean }> = [];
  const visit = (items: readonly ParagraphContent[], visible = true): void => {
    for (const item of items) {
      const itemVisible = visible && !isHiddenRevision(item.type, mode);
      if (item.type === "run") {
        for (const child of item.content) {
          if (child.type === "shape")
            shapes.push({ shape: child.shape, visible: itemVisible });
        }
      } else if (item.type === "hyperlink") {
        visit(item.children, itemVisible);
      } else if (item.type === "complexField") {
        visit(item.fieldResult, itemVisible);
      } else if ("content" in item) {
        visit(item.content, itemVisible);
      }
    }
  };
  visit(content);
  return shapes;
};

/** Visible characters retain offsets in the authored paragraph, including hidden revisions. */
const getVisibleParagraphProjection = (
  paragraph: Paragraph,
  mode: DisplayMode | undefined,
) => {
  if (mode === undefined || mode === "all-markup") {
    const projection = joinSearchProjections(
      paragraph.content.map(getParagraphContentSearchProjection),
    );
    return { ...projection, offsets: [], hiddenContentBarriers: [] };
  }
  let text = "";
  let authoredOffset = 0;
  const offsets: number[] = [];
  const hiddenContentBarriers: number[] = [];
  const replacementBarriers: number[] = [];
  const atomicContentRanges: { start: number; end: number }[] = [];
  const fieldTextRanges: { start: number; end: number }[] = [];
  const excludedTextRanges: { start: number; end: number }[] = [];
  const pageBreakOffsets: number[] = [];
  const visit = (items: readonly ParagraphContent[]): void => {
    for (const item of items) {
      if (isHiddenRevision(item.type, mode)) {
        // Hidden source can carry anchors without a searchable character. Its
        // boundary must survive even when authored text offsets stay adjacent.
        hiddenContentBarriers.push(text.length);
        authoredOffset += getParagraphContentSearchProjection(item).text.length;
        continue;
      }
      if (item.type === "hyperlink") {
        visit(item.children);
        continue;
      }
      if (item.type === "complexField" || item.type === "simpleField") {
        const start = text.length;
        visit(item.type === "complexField" ? item.fieldResult : item.content);
        fieldTextRanges.push({ start, end: text.length });
        if (isPageDependentSearchField(item.instruction))
          excludedTextRanges.push({ start, end: text.length });
        continue;
      }
      if (item.type !== "run" && "content" in item) {
        visit(item.content);
        continue;
      }
      const part = getParagraphContentSearchProjection(item);
      for (const offset of part.replacementBarriers ?? [])
        replacementBarriers.push(text.length + offset);
      for (const range of part.atomicContentRanges ?? [])
        atomicContentRanges.push({
          start: text.length + range.start,
          end: text.length + range.end,
        });
      for (const range of part.fieldTextRanges ?? [])
        fieldTextRanges.push({
          start: text.length + range.start,
          end: text.length + range.end,
        });
      for (const range of part.excludedTextRanges ?? [])
        excludedTextRanges.push({
          start: text.length + range.start,
          end: text.length + range.end,
        });
      for (const offset of part.pageBreakOffsets)
        pageBreakOffsets.push(text.length + offset);
      for (let index = 0; index < part.text.length; index++)
        offsets.push(authoredOffset + index);
      text += part.text;
      authoredOffset += part.text.length;
    }
  };
  visit(paragraph.content);
  return {
    text,
    offsets,
    hiddenContentBarriers,
    pageBreakOffsets,
    excludedTextRanges,
    fieldTextRanges,
    atomicContentRanges,
    replacementBarriers,
  };
};

/** Authored paragraph text displayed by comment UI, using the search owner. */
export const getFindParagraphText = (paragraph: Paragraph): string =>
  getVisibleParagraphProjection(paragraph, undefined).text;

const findInParagraphWithPattern = (
  paragraph: Paragraph,
  pattern: RegExp,
  options: FindOptions,
  paragraphIndex: number,
): ParagraphFindMatch[] => {
  const projection = getVisibleParagraphProjection(
    paragraph,
    options.displayMode,
  );
  if (!projection.text) {
    return [];
  }

  return findAllMatchesWithPattern(projection.text, pattern)
    .filter(
      ({ start, end }) =>
        !projection.pageBreakOffsets.some(
          (offset) => offset > start && offset < end,
        ) &&
        !(projection.excludedTextRanges ?? []).some(
          (range) => range.start < end && range.end > start,
        ),
    )
    .map(({ start, end }) => ({
      paragraphIndex,
      replacement: replacementForProjection({ projection, start, end }),
      contentIndex: findContentIndexAtOffset(
        paragraph,
        projection.offsets.at(start) ?? start,
      ),
      startOffset: projection.offsets.at(start) ?? start,
      endOffset: (itemBefore(projection.offsets, end) ?? end - 1) + 1,
      text: projection.text.slice(start, end),
    }));
};

export const findInParagraph = (
  paragraph: Paragraph,
  searchText: string,
  options: FindOptions,
  paragraphIndex: number,
): ParagraphFindMatch[] => {
  const pattern = createSearchPattern(searchText, options);
  if (!pattern) {
    return [];
  }
  return findInParagraphWithPattern(
    paragraph,
    pattern,
    options,
    paragraphIndex,
  );
};

type ReplacementProjectionOptions = {
  projection: SearchProjection & {
    offsets: number[];
    hiddenContentBarriers: number[];
  };
  start: number;
  end: number;
};
const replacementForProjection = ({
  projection,
  start,
  end,
}: ReplacementProjectionOptions): ReplaceEligibility => {
  if (
    projection.hiddenContentBarriers.some(
      (offset) => offset > start && offset < end,
    )
  )
    return { status: "blocked", reason: "hidden-content" };
  if (
    (projection.fieldTextRanges ?? []).some(
      (range) => range.start < end && range.end > start,
    )
  )
    return { status: "blocked", reason: "field-result" };
  if (
    (projection.atomicContentRanges ?? []).some(
      (range) => range.start < end && range.end > start,
    )
  )
    return { status: "blocked", reason: "atomic-content" };
  if (
    (projection.replacementBarriers ?? []).some(
      (offset) => offset > start && offset < end,
    )
  )
    return { status: "blocked", reason: "atomic-content" };
  for (let offset = start + 1; offset < end; offset++) {
    if (
      (projection.offsets.at(offset) ?? offset) !==
      (itemBefore(projection.offsets, offset) ?? offset - 1) + 1
    )
      return { status: "blocked", reason: "hidden-content" };
  }
  return { status: "allowed" };
};

type ParagraphVisitor = (
  paragraph: Paragraph,
  paragraphIndex: number,
  visible: boolean,
) => void;

const forEachParagraph = (
  blocks: readonly BlockContent[],
  visit: ParagraphVisitor,
  displayMode?: DisplayMode,
): void => {
  let paragraphIndex = 0;
  const walkBlocks = (items: readonly BlockContent[], visible = true): void => {
    for (const block of items) {
      if (isParagraph(block)) {
        visit(block, paragraphIndex, visible);
        paragraphIndex++;
        continue;
      }
      if (isTable(block)) {
        walkTable(block, visible);
        continue;
      }
      if (isBlockContainer(block)) {
        walkBlocks(block.content, visible);
      }
    }
  };

  const walkTable = (table: Table, visible: boolean): void => {
    for (const row of table.rows) {
      if (!isTableRow(row)) {
        continue;
      }
      for (const cell of row.cells) {
        if (isTableCell(cell)) {
          walkBlocks(
            cell.content,
            visible &&
              isVisibleStructure(row.structuralChange, displayMode) &&
              isVisibleStructure(cell.structuralChange, displayMode),
          );
        }
      }
    }
  };

  walkBlocks(blocks);
};

const isVisibleStructure = (
  change: TableStructuralChangeInfo | undefined,
  mode: DisplayMode | undefined,
): boolean => {
  if (mode === undefined || mode === "all-markup" || !change) return true;
  let kind: "ins" | "del" | "merge";
  switch (change.type) {
    case "tableRowInsertion":
    case "tableCellInsertion":
      kind = "ins";
      break;
    case "tableRowDeletion":
    case "tableCellDeletion":
      kind = "del";
      break;
    case "tableCellMerge":
      kind = "merge";
      break;
    default: {
      const exhaustive: never = change;
      return exhaustive;
    }
  }
  return isTableCellRetainedInReviewView(
    kind,
    mode === "original" ? "original" : "final",
  );
};

// Pagination-derived results vary by rendered occurrence or become stale when
// layout changes. They cannot participate in count-once search of shared parts.
const PAGE_DEPENDENT_SEARCH_FIELDS = new Set([
  "PAGE",
  "NUMPAGES",
  "SECTIONPAGES",
  "PAGEREF",
]);

export const isPageDependentSearchField = (instruction: string): boolean =>
  PAGE_DEPENDENT_SEARCH_FIELDS.has(parseFieldType(instruction));

type SearchProjection = {
  text: string;
  pageBreakOffsets: number[];
  excludedTextRanges?: { start: number; end: number }[];
  fieldTextRanges?: { start: number; end: number }[];
  atomicContentRanges?: { start: number; end: number }[];
  replacementBarriers?: number[];
};

const joinSearchProjections = (
  parts: readonly SearchProjection[],
): SearchProjection => {
  let text = "";
  const pageBreakOffsets: number[] = [];
  const replacementBarriers: number[] = [];
  const atomicContentRanges: { start: number; end: number }[] = [];
  const fieldTextRanges: { start: number; end: number }[] = [];
  const excludedTextRanges: { start: number; end: number }[] = [];
  for (const part of parts) {
    const baseOffset = text.length;
    text += part.text;
    for (const offset of part.replacementBarriers ?? [])
      replacementBarriers.push(baseOffset + offset);
    for (const range of part.atomicContentRanges ?? [])
      atomicContentRanges.push({
        start: baseOffset + range.start,
        end: baseOffset + range.end,
      });
    for (const range of part.fieldTextRanges ?? [])
      fieldTextRanges.push({
        start: baseOffset + range.start,
        end: baseOffset + range.end,
      });
    for (const range of part.excludedTextRanges ?? [])
      excludedTextRanges.push({
        start: baseOffset + range.start,
        end: baseOffset + range.end,
      });
    for (const offset of part.pageBreakOffsets) {
      pageBreakOffsets.push(baseOffset + offset);
    }
  }
  return {
    text,
    pageBreakOffsets,
    excludedTextRanges,
    fieldTextRanges,
    atomicContentRanges,
    replacementBarriers,
  };
};

const getRunSearchProjection = (run: Run): SearchProjection => {
  let text = "";
  const pageBreakOffsets: number[] = [];
  const replacementBarriers: number[] = [];
  const atomicContentRanges: { start: number; end: number }[] = [];
  for (const item of run.content) {
    switch (item.type) {
      case "preservedXml":
        if (!item.text) replacementBarriers.push(text.length);
        atomicContentRanges.push({
          start: text.length,
          end: text.length + item.text.length,
        });
        text += item.text;
        break;
      case "text":
        text += item.text;
        break;
      case "symbol": {
        const character = decodeOoxmlSymbolCharacter(item.char);
        if (character) text += character;
        else replacementBarriers.push(text.length);
        break;
      }
      case "tab":
        text += "\t";
        break;
      case "softHyphen":
      case "noBreakHyphen":
        text += HYPHEN_TEXT_CARRIERS[item.type];
        break;
      case "break":
        if (item.breakType === "page") pageBreakOffsets.push(text.length);
        else text += "\n";
        break;
      case "footnoteRef":
      case "endnoteRef":
      case "drawing":
      case "shape":
      case "noteMarker":
      case "fieldChar":
      case "instrText":
      case "renderedPageBreak":
        replacementBarriers.push(text.length);
        break;
      default: {
        const unprojected: never = item;
        panic(`Unsupported run content: ${JSON.stringify(unprojected)}`);
      }
    }
  }
  return { text, pageBreakOffsets, atomicContentRanges, replacementBarriers };
};

// A transparent wrapper inside the link is read through: the text it holds is
// the link's text, and the editor puts it on the line.
const getHyperlinkSearchProjection = (hyperlink: Hyperlink): SearchProjection =>
  joinSearchProjections(
    hyperlink.children.map(getParagraphContentSearchProjection),
  );

/** Nothing on the line: a marker, or markup with no text under it. */
const noSearchText = (): SearchProjection => ({
  text: "",
  pageBreakOffsets: [],
  replacementBarriers: [0],
});

/**
 * The text one paragraph content item puts on the line, for searching.
 *
 * A `switch` with a `never` default rather than an `if`-chain ending in the
 * empty projection: a chain answers "no text" for a member nobody considered,
 * and a member that holds runs and answers "no text" is text the reader can
 * see and find cannot. That is what the revision wrappers and the transparent
 * inline wrappers were doing — a search for a phrase inside a `w:bdo`, a smart
 * tag or an insertion found nothing.
 *
 * The offsets this produces are resolved back to an editor position by
 * `resolveFindMatchRange`, against the text `getSearchableParagraphText`
 * builds from the ProseMirror tree. So the two have to agree character for
 * character, and this one mirrors that one: every text node counts, including
 * the deleted and moved-away text the editor still shows struck through. A
 * member skipped here shifts every later offset and the replacement lands on
 * the wrong characters.
 */
const getParagraphContentSearchProjection = (
  content: ParagraphContent,
): SearchProjection => {
  switch (content.type) {
    case "run":
      return getRunSearchProjection(content);
    case "hyperlink":
      return getHyperlinkSearchProjection(content);
    // Every member of these is paragraph content, so the same projection reads
    // it: a narrowing per type would be a mirror of the union that drifts the
    // next time the union grows.
    case "inlineSdt":
    case "inlineWrapper":
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return joinSearchProjections(
        content.content.map(getParagraphContentSearchProjection),
      );
    case "simpleField":
    case "complexField": {
      const projection = joinSearchProjections(
        content.type === "simpleField"
          ? content.content.map(getParagraphContentSearchProjection)
          : content.fieldResult.map(getRunSearchProjection),
      );
      // Field results are searchable, but replacement cannot edit their source
      // atom safely. Keep all field edits outside this search replacement API.
      const part = {
        ...projection,
        fieldTextRanges: [{ start: 0, end: projection.text.length }],
      };
      return isPageDependentSearchField(content.instruction)
        ? { ...part, excludedTextRanges: [{ start: 0, end: part.text.length }] }
        : part;
    }
    case "preservedInline":
      return {
        text: content.text,
        pageBreakOffsets: [],
        atomicContentRanges: [{ start: 0, end: content.text.length }],
      };
    case "bookmarkStart":
    case "bookmarkEnd":
    case "commentRangeStart":
    case "commentRangeEnd":
    case "commentReference":
    case "moveFromRangeStart":
    case "moveFromRangeEnd":
    case "moveToRangeStart":
    case "moveToRangeEnd":
    case "mathEquation":
      return noSearchText();
    default: {
      const unprojected: never = content;
      panic(`Unsupported paragraph content: ${JSON.stringify(unprojected)}`);
    }
  }
};

const findContentIndexAtOffset = (
  paragraph: Paragraph,
  offset: number,
): number => {
  let currentOffset = 0;
  for (
    let contentIndex = 0;
    contentIndex < paragraph.content.length;
    contentIndex++
  ) {
    const item = paragraph.content[contentIndex];
    if (!item) {
      continue;
    }
    const itemLength = getParagraphContentSearchProjection(item).text.length;
    if (currentOffset + itemLength > offset) {
      return contentIndex;
    }
    currentOffset += itemLength;
  }
  return Math.max(0, paragraph.content.length - 1);
};

const isRecord = (value: unknown): value is Record<PropertyKey, unknown> =>
  typeof value === "object" && value !== null;

const isParagraph = (value: unknown): value is Paragraph =>
  isRecord(value) &&
  value["type"] === "paragraph" &&
  Array.isArray(value["content"]);

const isTable = (value: unknown): value is Table =>
  isRecord(value) && value["type"] === "table" && Array.isArray(value["rows"]);

const isTableRow = (value: unknown): value is TableRow =>
  isRecord(value) && Array.isArray(value["cells"]);

const isTableCell = (value: unknown): value is TableCell =>
  isRecord(value) && Array.isArray(value["content"]);

const isBlockContainer = (
  value: unknown,
): value is Extract<BlockContent, { type: "blockSdt" | "blockCustomXml" }> =>
  isRecord(value) &&
  (value["type"] === "blockSdt" || value["type"] === "blockCustomXml") &&
  Array.isArray(value["content"]);
