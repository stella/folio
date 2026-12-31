import { panic } from "better-result";

import {
  getFolioDocumentOutline,
  readFolioDocumentSection,
} from "@stll/folio-core/ai-edits/scoped-reading";
import {
  createFolioAITextRangeHandle,
  isFolioAIContentBlock,
} from "@stll/folio-core/ai-edits/snapshot";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  getFolioDocumentOperationIssues,
} from "@stll/folio-core/document-operations";
import type {
  FolioAIBlock,
  FolioAIEditNormalization,
  FolioAIEditSnapshot,
  FolioAITextRangeHandle,
  FolioDocumentOperation,
  FolioDocumentOperationBatch,
  FolioDocumentOperationReceipt,
  FolioDocumentOperationResult,
  FolioDocumentStoryHandle,
  FolioGuardedDocumentOperationBatch,
} from "@stll/folio-core/server";
import { sliceText } from "@stll/folio-core/utils/sliceText";

import type { FolioAgentBridge } from "./bridge";
import { getDecodedCommentHandlers, getOperationSession } from "./bridge";
import {
  decodeCommentId,
  decodeMainStoryTextRangeHandle,
  decodeSectionHandle,
  decodeStoryHandle,
} from "./codecs";
import {
  explainTextTooLong,
  type FolioAgentReadOperations,
  MAX_OPERATION_TEXT_LENGTH,
  parseAddCommentInput,
  parseSuggestChangesInput,
  prepareFolioAgentDocumentOperationBatch,
} from "./parse";
import {
  spaceTolerantExpression,
  spaceTolerantReplacement,
} from "./space-equivalence";
import type { FolioAgentToolOptions } from "./suggest-changes-options";
import type {
  FolioAgentToolInputByName,
  FolioToolCallResultFor,
} from "./tool-contract";
import { FOLIO_AGENT_TOOL_NAMES } from "./types";
import type {
  FolioAgentApplyOperationsSummary,
  FolioAgentBlock,
  FolioAgentCommentFilter,
  FolioAgentFindTextResult,
  FolioAgentInputNormalization,
  FolioAgentStoryFindTextResult,
  FolioAgentStoryTextMatch,
  FolioAgentTextMatch,
  FolioAgentToolName,
  FolioToolCallResult,
} from "./types";

const isPlainObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isNonEmptyString = (value: unknown): value is string =>
  typeof value === "string" && value.length > 0;

const ok = <TResult>(result: TResult): FolioToolCallResult<TResult> => ({
  ok: true,
  result,
});
const fail = (error: string): FolioToolCallResult<never> => ({
  ok: false,
  error,
});

const VALID_TOOL_NAMES: readonly string[] = Object.values(
  FOLIO_AGENT_TOOL_NAMES,
);

type Anchors = FolioAIEditSnapshot["anchors"];

/**
 * The content hash the snapshot recorded for an editable block, which a
 * caller echoes as `precondition.blockContentHash`. It covers more than the
 * text, so it is read from the anchor, never recomputed from `text`.
 */
const blockContentHashOf = (anchors: Anchors, blockId: string): string =>
  (Object.hasOwn(anchors, blockId) ? anchors[blockId] : undefined)
    ?.contentHash ?? panic("An editable snapshot block has an anchor.");

/**
 * A snapshot block as a `read_document` / `read_section` row. The authored
 * numbering state and effective list reference stay separate; the display
 * label carries the number the reader sees. Absent references stay omitted.
 */
const toAgentBlock =
  (anchors: Anchors) =>
  (block: FolioAIBlock): FolioAgentBlock => {
    const fields = { blockId: block.id, text: block.text };
    switch (block.kind) {
      case "paragraph":
      case "heading":
      case "listItem":
        return {
          ...fields,
          blockContentHash: blockContentHashOf(anchors, block.id),
          kind: block.kind,
          ...(block.displayLabel !== undefined && {
            displayLabel: block.displayLabel,
          }),
          ...(block.headingLevel !== undefined && {
            headingLevel: block.headingLevel,
          }),
          statedNumbering: block.statedNumbering,
          ...(block.listReference !== undefined && {
            listReference: block.listReference,
          }),
        };
      case "diagnostic":
        return {
          ...fields,
          kind: block.kind,
          ...(block.displayLabel !== undefined && {
            displayLabel: block.displayLabel,
          }),
          ...(block.headingLevel !== undefined && {
            headingLevel: block.headingLevel,
          }),
        };
      default: {
        const unreachable: never = block;
        return panic("Unhandled agent snapshot block kind", {
          block: unreachable,
        });
      }
    }
  };

/** `find_text` requires a short `query` and caps how much of a large match set it returns in one call. */
const MAX_QUERY_LENGTH = 1_000;
const MAX_FIND_MATCHES = 200;

/**
 * Execute one tool call against a {@link FolioAgentBridge}. Every EXPECTED
 * failure — bad arguments, an unknown tool name, a capability the bridge does
 * not implement, a domain-level skip — comes back as `{ ok: false, error }`
 * with a message meant to be fed straight back to the model; it is never
 * thrown. This function is the sole boundary layer allowed to catch an
 * unexpected throw from the bridge and fold it into that same shape (per
 * AGENTS.md, try/catch is acceptable at boundary layers).
 *
 * Every bridge member used here ({@link FolioDocxReviewer} and the live-editor
 * ref) is synchronous, so this stays synchronous too.
 */
export const executeFolioToolCallUntyped = (
  name: string,
  args: unknown,
  bridge: FolioAgentBridge,
  options: FolioAgentToolOptions = {},
): FolioToolCallResult => {
  if (!VALID_TOOL_NAMES.includes(name)) {
    return fail(
      `Unknown tool "${name}". Valid tools: ${VALID_TOOL_NAMES.join(", ")}.`,
    );
  }

  try {
    return dispatch(name, args, bridge, options);
  } catch (error) {
    return fail(error instanceof Error ? error.message : String(error));
  }
};

export function executeFolioToolCall<TName extends FolioAgentToolName>(
  name: TName,
  args: FolioAgentToolInputByName[TName],
  bridge: FolioAgentBridge,
  options?: FolioAgentToolOptions,
): FolioToolCallResultFor<TName>;
export function executeFolioToolCall(
  name: string,
  args: unknown,
  bridge: FolioAgentBridge,
  options: FolioAgentToolOptions = {},
): FolioToolCallResult {
  return executeFolioToolCallUntyped(name, args, bridge, options);
}

const dispatch = (
  name: string,
  args: unknown,
  bridge: FolioAgentBridge,
  options: FolioAgentToolOptions,
): FolioToolCallResult => {
  if (!isFolioAgentToolName(name)) {
    return fail(`Unknown tool "${name}".`);
  }
  return TOOL_HANDLERS[name](args, bridge, options);
};

const readDocument = (
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readDocument> => {
  // The snapshot carries the document's blank paragraphs so operations and the
  // comparison can address them. A model reading the document wants its
  // content, not a line per blank line.
  const snapshot = bridge.snapshot();
  const blocks = snapshot.blocks.filter(isFolioAIContentBlock);
  return ok(blocks.map(toAgentBlock(snapshot.anchors)));
};

const getDocumentOutline = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.getDocumentOutline> => {
  const maxDepth = isPlainObject(args) ? args["maxDepth"] : undefined;
  if (
    maxDepth !== undefined &&
    (typeof maxDepth !== "number" ||
      !Number.isInteger(maxDepth) ||
      maxDepth < 1 ||
      maxDepth > 9)
  ) {
    return fail(
      "get_document_outline's `maxDepth` must be an integer from 1 to 9.",
    );
  }
  const outline = getFolioDocumentOutline(bridge.snapshot());
  const depth = maxDepth ?? 3;
  const sections = outline.sections
    .filter(({ level }) => level <= depth)
    .map((entry) => {
      const page =
        bridge.getTargetPage?.({
          type: "block",
          story: "main",
          blockId: entry.headingBlockId,
        }) ?? undefined;
      return page === undefined ? entry : Object.assign({}, entry, { page });
    });
  return ok({
    sections,
    totalSections: outline.sections.length,
    truncated: sections.length < outline.sections.length,
  });
};

const readSection = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readSection> => {
  if (!isPlainObject(args)) {
    return fail(
      "read_section expects a section `handle` from get_document_outline.",
    );
  }
  const handle = decodeSectionHandle(args["handle"]);
  if (handle === null) {
    return fail(
      "read_section requires a valid `handle` from get_document_outline.",
    );
  }
  const maxBlocks = args["maxBlocks"] ?? 100;
  if (
    typeof maxBlocks !== "number" ||
    !Number.isInteger(maxBlocks) ||
    maxBlocks < 1 ||
    maxBlocks > 200
  ) {
    return fail("read_section's `maxBlocks` must be an integer from 1 to 200.");
  }
  const afterBlockId = args["afterBlockId"];
  if (afterBlockId !== undefined && !isNonEmptyString(afterBlockId)) {
    return fail(
      "read_section's `afterBlockId` must be a non-empty string when provided.",
    );
  }

  const snapshot = bridge.snapshot();
  const resolved = readFolioDocumentSection(snapshot, handle);
  if (resolved.status === "missing") {
    return fail(
      "The section no longer exists; run get_document_outline again.",
    );
  }
  if (resolved.status === "stale") {
    return fail(
      "The section heading changed; run get_document_outline again for a fresh handle.",
    );
  }

  let startIndex = 0;
  if (afterBlockId !== undefined) {
    const cursorIndex = resolved.section.blocks.findIndex(
      ({ id }) => id === afterBlockId,
    );
    if (cursorIndex === -1) {
      return fail("read_section's `afterBlockId` is not part of this section.");
    }
    startIndex = cursorIndex + 1;
  }
  const selected = resolved.section.blocks.slice(
    startIndex,
    startIndex + maxBlocks,
  );
  const hasMore = startIndex + selected.length < resolved.section.blocks.length;
  const lastBlockId = selected.at(-1)?.id;
  return ok({
    handle,
    heading: resolved.section.heading,
    blocks: selected.map(toAgentBlock(snapshot.anchors)),
    totalBlocks: resolved.section.blocks.length,
    truncated: hasMore,
    ...(hasMore &&
      lastBlockId !== undefined && { nextAfterBlockId: lastBlockId }),
  });
};

const readStory = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readStory> => {
  if (!bridge.readStory) {
    return fail("This editor surface does not support story reads.");
  }
  const parsed = isPlainObject(args) ? decodeStoryHandle(args["handle"]) : null;
  if (parsed === null) {
    return fail(
      "read_story requires a valid typed `handle` from list_stories.",
    );
  }
  const story = bridge.readStory(parsed);
  if (story === null) {
    return fail("The requested story was not found; run list_stories again.");
  }
  const scoped =
    parsed.type === "header" || parsed.type === "footer"
      ? bridge.forStory?.(parsed)
      : undefined;
  if (scoped === undefined || scoped === null) return ok(story);
  const snapshot = scoped.snapshot();
  return ok({
    ...story,
    blocks: snapshot.blocks.map(toAgentBlock(snapshot.anchors)),
  });
};

const CONTEXT_RADIUS = 40;
const WORD_CHARACTER_AT_END = /[\p{L}\p{M}\p{N}_]$/u;

/** Whether `[start, end)` of a block's text starts or ends inside a note reference's marker. */
const cutsIntoNoteReference = (
  block: FolioAIBlock,
  start: number,
  end: number,
): boolean => {
  switch (block.kind) {
    case "diagnostic":
      return false;
    case "paragraph":
    case "heading":
    case "listItem":
      return (block.structuralBoundaries ?? []).some(
        (boundary) =>
          boundary.type === "noteReference" &&
          [start, end].some(
            (offset) =>
              offset > boundary.offset &&
              offset < boundary.offset + boundary.length,
          ),
      );
    default: {
      const unreachable: never = block;
      return panic("Unhandled agent snapshot block kind", {
        block: unreachable,
      });
    }
  }
};
const WORD_CHARACTER_AT_START = /^[\p{L}\p{M}\p{N}_]/u;
/**
 * Window (UTF-16 code units) sliced on each side of a match for the
 * whole-word boundary check. The regexes above only ever test the single
 * grapheme adjacent to the match, but a surrogate pair or a base character
 * with stacked combining marks can span a few code units — this window is
 * generous enough to cover that while staying a constant, not
 * `block.text.length`. Without a bound, `.slice(0, at)` / `.slice(at + len)`
 * on every match makes a whole-word search O(n^2) in the block's length.
 */
const WORD_BOUNDARY_WINDOW = 8;

/** All matches for `query`, capped at `limit`; `totalMatches` still counts every occurrence. */
type FindTextMatches<TMatch = FolioAgentTextMatch> = {
  matches: TMatch[];
  totalMatches: number;
};

type FindTextMatchesOptions = {
  blocks: FolioAIBlock[];
  anchors: Anchors;
  query: string;
  matchCase: boolean;
  wholeWord: boolean;
  getTargetPage?:
    ((target: FolioAITextRangeHandle) => number | null) | undefined;
  pageFilter?: number | undefined;
  limit: number;
};

const findTextMatches = ({
  blocks,
  anchors,
  query,
  matchCase,
  wholeWord,
  getTargetPage,
  pageFilter,
  limit,
}: FindTextMatchesOptions): FindTextMatches => {
  const matches: FolioAgentTextMatch[] = [];
  let totalMatches = 0;
  const expression = spaceTolerantExpression(query, matchCase);
  for (const block of blocks) {
    // A diagnostic stands for content folio cannot edit: no range in it can
    // be addressed.
    if (block.kind === "diagnostic") continue;
    let occurrence = 0;
    let blockContentHash: string | undefined;
    for (const match of block.text.matchAll(expression)) {
      const at = match.index;
      const matchedText = match[0];
      if (
        wholeWord &&
        (WORD_CHARACTER_AT_END.test(
          block.text.slice(Math.max(0, at - WORD_BOUNDARY_WINDOW), at),
        ) ||
          WORD_CHARACTER_AT_START.test(
            block.text.slice(
              at + matchedText.length,
              at + matchedText.length + WORD_BOUNDARY_WINDOW,
            ),
          ))
      ) {
        continue;
      }
      // A footnote/endnote marker (`[^1]`) is a reference, not text: a match
      // that starts or ends inside one names no text a range could select.
      if (cutsIntoNoteReference(block, at, at + matchedText.length)) {
        continue;
      }
      const range = createFolioAITextRangeHandle({
        blockId: block.id,
        text: block.text,
        startOffset: at,
        endOffset: at + matchedText.length,
      });
      if (range === null) {
        continue;
      }
      const page = getTargetPage?.(range) ?? undefined;
      if (pageFilter !== undefined && page !== pageFilter) {
        continue;
      }
      totalMatches += 1;
      if (matches.length < limit) {
        const contextStart = Math.max(0, at - CONTEXT_RADIUS);
        const contextEnd = Math.min(
          block.text.length,
          at + matchedText.length + CONTEXT_RADIUS,
        );
        blockContentHash ??= blockContentHashOf(anchors, block.id);
        matches.push({
          type: "main",
          story: { type: "main" },
          blockId: block.id,
          blockContentHash,
          range,
          occurrenceInBlock: occurrence,
          context: sliceText({
            text: block.text,
            units: "codeUnits",
            start: contextStart,
            end: contextEnd,
          }),
          ...(page !== undefined && page !== null && { page }),
        });
      }
      occurrence += 1;
    }
  }
  return { matches, totalMatches };
};

type FindStoryTextMatchesOptions = {
  text: string;
  story: Exclude<FolioDocumentStoryHandle, { type: "main" }>;
  query: string;
  matchCase: boolean;
  wholeWord: boolean;
  limit: number;
};

const findStoryTextMatches = ({
  text,
  story,
  query,
  matchCase,
  wholeWord,
  limit,
}: FindStoryTextMatchesOptions): FindTextMatches<FolioAgentStoryTextMatch> => {
  const matches: FolioAgentStoryTextMatch[] = [];
  let totalMatches = 0;
  const expression = spaceTolerantExpression(query, matchCase);
  for (const match of text.matchAll(expression)) {
    const at = match.index;
    const matchedText = match[0];
    if (
      wholeWord &&
      (WORD_CHARACTER_AT_END.test(
        text.slice(Math.max(0, at - WORD_BOUNDARY_WINDOW), at),
      ) ||
        WORD_CHARACTER_AT_START.test(
          text.slice(
            at + matchedText.length,
            at + matchedText.length + WORD_BOUNDARY_WINDOW,
          ),
        ))
    ) {
      continue;
    }
    if (matches.length < limit) {
      matches.push({
        type: "story",
        story,
        startOffset: at,
        endOffset: at + matchedText.length,
        occurrenceInStory: totalMatches,
        context: sliceText({
          text,
          units: "codeUnits",
          start: Math.max(0, at - CONTEXT_RADIUS),
          end: Math.min(text.length, at + matchedText.length + CONTEXT_RADIUS),
        }),
      });
    }
    totalMatches += 1;
  }
  return { matches, totalMatches };
};

const findText = (
  args: unknown,
  bridge: FolioAgentBridge,
  limit: number = MAX_FIND_MATCHES,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.findText> => {
  if (!isPlainObject(args)) {
    return fail("find_text expects an object with a non-empty `query` string.");
  }
  const query = args["query"];
  const matchCase = args["matchCase"];
  const wholeWord = args["wholeWord"];
  if (!isNonEmptyString(query)) {
    return fail("find_text requires a non-empty string `query`.");
  }
  if (query.length > MAX_QUERY_LENGTH) {
    return fail(
      `find_text's \`query\` is ${query.length.toLocaleString()} characters, over the ${MAX_QUERY_LENGTH.toLocaleString()}-character limit; shorten it.`,
    );
  }
  if (matchCase !== undefined && typeof matchCase !== "boolean") {
    return fail("find_text's `matchCase` must be a boolean when provided.");
  }
  if (wholeWord !== undefined && typeof wholeWord !== "boolean") {
    return fail("find_text's `wholeWord` must be a boolean when provided.");
  }

  const scope = args["scope"];
  const snapshot = bridge.snapshot();
  let blocks = snapshot.blocks.filter(isFolioAIContentBlock);
  let getTargetPage:
    ((target: FolioAITextRangeHandle) => number | null) | undefined;
  let pageFilter: number | undefined;
  if (scope !== undefined) {
    if (!isPlainObject(scope) || !isNonEmptyString(scope["type"])) {
      return fail(
        "find_text's `scope` must be a document, section, page, or story scope.",
      );
    }
    if (scope["type"] === "section") {
      const handle = decodeSectionHandle(scope["handle"]);
      if (handle === null) {
        return fail(
          "find_text's section scope requires a handle from get_document_outline.",
        );
      }
      const section = readFolioDocumentSection(snapshot, handle);
      if (section.status !== "found") {
        return fail(
          "The scoped section is stale or missing; run get_document_outline again.",
        );
      }
      blocks = section.section.blocks;
    } else if (scope["type"] === "page") {
      const page = scope["page"];
      if (typeof page !== "number" || !Number.isInteger(page) || page < 1) {
        return fail("find_text's page scope requires an integer `page` >= 1.");
      }
      if (!bridge.getTargetPage) {
        return fail(
          "This editor surface cannot search by page without live pagination.",
        );
      }
      const pageCount = bridge.getPageCount?.();
      if (pageCount !== undefined && page > pageCount) {
        return fail(
          `find_text's page (${page}) exceeds the document's page count (${pageCount}).`,
        );
      }
      getTargetPage = bridge.getTargetPage;
      pageFilter = page;
    } else if (scope["type"] === "story") {
      const handle = decodeStoryHandle(scope["handle"]);
      if (handle === null) {
        return fail(
          "find_text's story scope requires a handle from list_stories.",
        );
      }
      if (handle.type !== "main") {
        if (!bridge.readStory) {
          return fail("This editor surface does not support story search.");
        }
        const story = bridge.readStory(handle);
        if (story === null) {
          return fail(
            "The scoped story was not found; run list_stories again.",
          );
        }
        const found = findStoryTextMatches({
          text: story.text,
          story: handle,
          query,
          matchCase: matchCase === true,
          wholeWord: wholeWord === true,
          limit,
        });
        return ok({
          matches: found.matches,
          truncated: found.totalMatches > found.matches.length,
          totalMatches: found.totalMatches,
        } satisfies FolioAgentStoryFindTextResult);
      }
    } else if (scope["type"] !== "document") {
      return fail(
        "find_text's `scope.type` must be document, section, page, or story.",
      );
    }
  }
  const { matches, totalMatches } = findTextMatches({
    blocks,
    anchors: snapshot.anchors,
    query,
    matchCase: matchCase === true,
    wholeWord: wholeWord === true,
    getTargetPage,
    pageFilter,
    limit,
  });
  const result: FolioAgentFindTextResult = {
    matches,
    truncated: totalMatches > matches.length,
    totalMatches,
  };
  return ok(result);
};

/**
 * `find_text` without its per-call cap: every match, for a host that turns
 * the matches into operations itself rather than showing them to a model.
 */
export const findAllText = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.findText> =>
  findText(args, bridge, Number.POSITIVE_INFINITY);

const isCommentFilter = (value: unknown): value is FolioAgentCommentFilter =>
  value === "all" || value === "open" || value === "resolved";

const readComments = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readComments> => {
  const filter = isPlainObject(args) ? args["filter"] : undefined;
  if (filter !== undefined && !isCommentFilter(filter)) {
    return fail(
      'read_comments\' `filter` must be one of "all", "open", "resolved" when provided.',
    );
  }
  const comments = bridge.getComments();
  if (filter === undefined || filter === "all") {
    return ok(comments);
  }
  const wantResolved = filter === "resolved";
  return ok(comments.filter((comment) => comment.resolved === wantResolved));
};

/**
 * Turn a `FolioAIEditSkipReason` into a plain-language reason a model can act
 * on — what to change and retry, not just a machine code.
 */
const explainSkipReason = (reason: string): string => {
  if (reason === "missingBlock") {
    return "blockId not found; re-read the document (read_document or find_text) and retry with a fresh block id.";
  }
  if (reason === "changedBlock") {
    return "the block changed since your snapshot; re-read the document and retry with fresh ids.";
  }
  if (reason === "ambiguousFind") {
    return "`find` matches more than once in this block; narrow it so it matches exactly once, or use a replaceBlock operation instead.";
  }
  if (reason === "missingFind") {
    return "`find` was not found in this block; re-read the block's current text and retry.";
  }
  if (reason === "unsupportedBlock") {
    return "this block does not support that operation; use read_document to inspect its kind and embedded content, then choose an operation for its text or containing structure. If none fits, tell the user this edit cannot be applied.";
  }
  if (reason === "unsupportedMode") {
    return "this operation does not support the requested mutation mode; inspect document operation capabilities and retry with a supported mode.";
  }
  if (reason === "atomicBatchRejected") {
    return "another operation in this atomic batch could not be applied; no operations were committed.";
  }
  if (reason === "preconditionFailed") {
    return "the target block changed after the operation was prepared; re-read the document and retry with a fresh operation.";
  }
  if (reason === "staleRange") {
    return "the selected range changed or shifted; run find_text again and retry with the fresh range.";
  }
  if (reason === "emptyOperation") {
    return "this operation has no effect; nothing to apply.";
  }
  if (reason === "pendingParagraphPropertyChange") {
    return "this paragraph already has an unresolved tracked formatting change; accept or reject that change before retrying.";
  }
  if (reason === "noopOperation") {
    return "this operation would not change the document (the text already matches what you asked for).";
  }
  if (reason === "documentVersionMismatch") {
    return "the document changed after these edits were proposed; re-read it and regenerate the edits against the current version.";
  }
  if (reason === "contentControlLock") {
    return "the edit reaches a locked part of the document: a content control whose content is locked, one that is locked against removal (also by deleting the paragraph or text that holds it), or a drawing kept as the file holds it; nothing was applied. Leave that part as it is: edit only the text around it, or tell the user it cannot be edited here.";
  }
  if (reason === "insideFieldInstruction") {
    return "the place is inside the code of a field that spans several paragraphs, where text shows nothing; nothing was applied. Insert before the field's first paragraph or after its last, which the message names.";
  }
  if (reason === "protectedReference") {
    return "the edit would change or remove a footnote/endnote reference (a `[^1]` / `[^e1]` marker), or write a marker as text; a reference is not text. Keep every marker your `find` covers in the replacement, in order, or match only the words beside it. To remove a note, use `deleteNote` with its marker.";
  }
  if (reason === "documentNotEditable") {
    return "the document is not open for editing right now; nothing was applied or queued. Ask the user to open it for editing, then retry.";
  }
  if (reason === "payloadDoesNotFit") {
    return "the operation supplies more values than its target has cells for; nothing was applied. Supply fewer cellTexts, or anchor the row or column where no merged cell takes a slot.";
  }
  if (reason === "splitsCharacter") {
    return "an offset falls inside a single character (between the two halves of an emoji or other surrogate pair, or, for a text change or split, between a letter and its combining marks or inside an emoji sequence); nothing was applied. Move the offset to the boundary before or after that character and retry.";
  }
  if (reason === "removedContent") {
    return "an earlier operation in this batch already deletes, rewrites, splits or merges this block, or edits an overlapping stretch of its text; nothing of this operation was applied. Re-read the document after this batch and send it again on its own.";
  }
  if (reason === "missingStyle") {
    return "`styleId` names no paragraph style this document defines (it is undefined, or a table or character style); nothing was applied. Use a paragraph style the document defines (the ones it offers are named after this reason), or `null` to clear the style.";
  }
  if (reason === "pendingDeletion") {
    return "this block is pending deletion (a tracked change deletes it; it reads as a blank block); nothing was applied, since text written there would join the next paragraph once the deletion is accepted. Reject that deletion first, or insert a new block next to it (insertAfterBlock / insertBeforeBlock).";
  }
  if (reason === "pendingParagraphMarkDeletion") {
    return "a paragraph mark this operation depends on is pending tracked deletion; nothing was applied. Resolve that change first.";
  }
  if (reason === "pendingParagraphMarkInsertion") {
    return "a paragraph mark this operation would record over is pending tracked insertion; nothing was applied. Resolve that change first.";
  }
  if (reason === "pendingTableInsertion") {
    return "the merge would run the paragraph, through one whose mark is pending deletion, into a table that is pending insertion; nothing was applied. Resolve the table's insertion or that deletion first.";
  }
  if (reason === "pendingTableChange") {
    return "the table, row, cell or grid this operation changes already carries a pending tracked change (a row pending insertion or deletion, a property or grid change); nothing was applied. Resolve that change first.";
  }
  if (reason === "existingRevisionConflict") {
    return "the edit touches another author's pending revision. Resolve that revision first or use existingRevisions: allow.";
  }
  if (reason === "missingNumbering") {
    return '`numbering` names a numbering instance this document does not define; nothing was applied. Re-read the document and use a `{ kind: "reference", numId, ilvl? }` the document defines (the one a neighbouring list item carries), or choose another numbering state.';
  }
  if (reason === "invalidResult") {
    return "applying this operation would have left a document that cannot be saved, so nothing from it was applied. Do not retry it as written; re-read the document and express the change differently.";
  }
  return reason;
};

const explainSkippedOperation = ({
  reason,
  message,
}: {
  reason: string;
  message?: string;
}) =>
  message === undefined
    ? explainSkipReason(reason)
    : `${explainSkipReason(reason)} (${message})`;

/**
 * Turn one apply-time `FolioAIEditNormalization` (an automatic adjustment the
 * applier made to an operation's input, e.g. splitting a multi-line
 * `insertAfterBlock` / `insertBeforeBlock` `text` into several paragraphs)
 * into the same `{ path, message }` shape lenient decoding reports, so the
 * model sees every normalization in one list regardless of where it happened.
 */
const explainApplyNormalization = (
  normalization: FolioAIEditNormalization,
): FolioAgentInputNormalization => {
  if (normalization.code === "splitMultilineText") {
    return {
      path: `operations[id=${normalization.id}].text`,
      message:
        `\`text\` contained line breaks; split into ${normalization.paragraphCount} ` +
        "consecutive paragraphs (one per non-blank line) instead of one paragraph with " +
        "embedded newlines.",
    };
  }
  if (normalization.code === "uniformReplacementFormatting") {
    return {
      path: `operations[id=${normalization.id}]`,
      message:
        "the replaced text carried more than one formatting, link or comment; the new text " +
        "takes the formatting of the first character it replaces and every link and comment " +
        "over the replaced text. Check the result if part of it should be formatted differently.",
    };
  }
  return {
    path: `operations[id=${normalization.id}].moveId`,
    message:
      `\`moveId\` "${normalization.moveId}" did not name exactly one deletion and one ` +
      "insertion in this batch, so the operation applied as an ordinary insertion or " +
      "deletion rather than half of a move.",
  };
};

type ApplyResultLike = {
  version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  applied: { id: string }[];
  queued?: { id: string }[];
  skipped: { id: string; reason: string; message?: string }[];
  issues?: FolioAgentApplyOperationsSummary["issues"];
  receipts?: FolioAgentApplyOperationsSummary["receipts"];
  normalizations?: readonly FolioAIEditNormalization[];
  paragraphs?: FolioDocumentOperationResult["paragraphs"];
};

type SummarizeApplyResultOptions = {
  result: ApplyResultLike;
  normalizations: readonly FolioAgentInputNormalization[];
  read: FolioAgentApplyOperationsSummary["read"];
};

const summarizeApplyResult = ({
  result,
  normalizations,
  read,
}: SummarizeApplyResultOptions): FolioAgentApplyOperationsSummary => ({
  version: result.version,
  read,
  paragraphs: (result.paragraphs ?? []).map(
    ({ blockId, blockContentHash }) => ({ blockId, blockContentHash }),
  ),
  applied: result.applied.map((entry) => ({ id: entry.id })),
  queued: (result.queued ?? []).map((entry) => ({ id: entry.id })),
  replayed: [],
  skipped: result.skipped.map((entry) => ({
    id: entry.id,
    reason: explainSkippedOperation(entry),
  })),
  issues: result.issues ?? [],
  receipts: result.receipts ?? [],
  normalizations: [
    ...normalizations,
    ...(result.normalizations ?? []).map(explainApplyNormalization),
  ],
});

/** Every operation skipped for one batch-wide reason, before anything reached the bridge. */
const rejectDocumentRead = (
  operations: readonly FolioDocumentOperation[],
  normalizations: readonly FolioAgentInputNormalization[],
): FolioAgentApplyOperationsSummary => {
  const skipped = operations.map(({ id }) => ({
    id,
    reason: "documentVersionMismatch" as const,
  }));
  return summarizeApplyResult({
    result: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      applied: [],
      skipped,
      issues: getFolioDocumentOperationIssues(operations, skipped),
      receipts: [],
    },
    normalizations,
    read: "document",
  });
};

/**
 * The operation with its `find` (or comment `quote`) spelled as the block
 * spells it, when it matches the block's text only once its spaces are
 * treated alike; the operation itself otherwise.
 */
const withBlockSpaces = <Operation extends FolioDocumentOperation>(
  blocks: readonly FolioAIBlock[],
  operation: Operation,
): Operation => {
  if (
    operation.type !== "replaceInBlock" &&
    !(operation.type === "commentOnBlock" && operation.quote !== undefined)
  )
    return operation;
  const block = blocks.find(({ id }) => id === operation.blockId);
  if (block === undefined) return operation;
  if (operation.type === "replaceInBlock") {
    const spelled = spaceTolerantReplacement({
      text: block.text,
      find: operation.find,
      replace: operation.replace,
    });
    return spelled === undefined ? operation : { ...operation, ...spelled };
  }
  const quote = operation.quote ?? "";
  const spelled = spaceTolerantReplacement({
    text: block.text,
    find: quote,
    replace: quote,
  });
  return spelled === undefined
    ? operation
    : { ...operation, quote: spelled.find };
};

/**
 * Attach a `precondition.blockContentHash` guard to every operation before
 * handing the batch to the bridge.
 *
 * When the caller (the model) already echoed a `precondition` on the
 * operation — sourced from a `blockContentHash` returned by an earlier
 * `read_document` / `read_section` / `find_text` call — that is honored
 * as-is: it is the only signal that can catch a document edit made
 * BETWEEN that read and this apply call.
 *
 * An operation that removes or rewrites a whole block always arrives with
 * one: the guarded contract parse refuses it otherwise
 * (`FOLIO_GUARDED_BLOCK_OPERATION_TYPES`). Any other operation without one
 * gets one stamped from this call's own fresh `bridge.snapshot()`. That
 * stamp cannot catch an edit made between calls (the snapshot is taken
 * right before applying), but it still guards a later operation in the
 * same batch against an earlier one touching the same block.
 */
type ApplyOperationsOptions = FolioAgentReadOperations & {
  existingRevisions?: FolioDocumentOperationBatch["existingRevisions"];
  normalizations?: readonly FolioAgentInputNormalization[];
};

type StampedOperations<Operation> = {
  operations: Operation[];
  spaced: FolioAgentInputNormalization[];
};

const stampOperations = <Operation extends FolioDocumentOperation>(
  snapshot: FolioAIEditSnapshot,
  given: readonly Operation[],
): StampedOperations<Operation> => {
  const operations: Operation[] = [];
  const spaced: FolioAgentInputNormalization[] = [];
  for (const original of given) {
    const operation = withBlockSpaces(snapshot.blocks, original);
    if (operation !== original) {
      const field = operation.type === "commentOnBlock" ? "quote" : "find";
      spaced.push({
        path: `operations[id=${operation.id}].${field}`,
        message: `\`${field}\` matched block text that differs from it only in ordinary versus no-break spaces; text the edit leaves unchanged keeps the block's spaces.`,
      });
    }
    if (operation.precondition !== undefined) {
      operations.push(operation);
      continue;
    }
    const blockId =
      operation.type === "replaceRange" ||
      operation.type === "commentOnRange" ||
      operation.type === "formatRange"
        ? operation.range.blockId
        : operation.blockId;
    const blockContentHash = snapshot.anchors[blockId]?.contentHash;
    operations.push({
      ...operation,
      ...(blockContentHash !== undefined && {
        precondition: { blockContentHash },
      }),
    });
  }
  return { operations, spaced };
};

const applyOperations = (
  bridge: FolioAgentBridge,
  options: ApplyOperationsOptions,
): FolioAgentApplyOperationsSummary => {
  const { existingRevisions, normalizations = [] } = options;
  // The pinned version is compared right before the batch reaches the
  // bridge, in the same synchronous call that applies it; a surface with no
  // version to compare refuses instead of applying unguarded.
  if (
    options.read === "document" &&
    bridge.getDocumentVersion?.() !== options.version
  ) {
    return rejectDocumentRead(options.operations, normalizations);
  }
  const snapshot = bridge.snapshot();
  const envelope = {
    ...(bridge.documentOperationMode !== undefined && {
      mode: bridge.documentOperationMode,
    }),
    ...(existingRevisions !== undefined && { existingRevisions }),
  };
  let spaced: FolioAgentInputNormalization[];
  let batch: FolioGuardedDocumentOperationBatch;
  switch (options.read) {
    case "document": {
      const stamped = stampOperations(snapshot, options.operations);
      spaced = stamped.spaced;
      batch = prepareFolioAgentDocumentOperationBatch({
        ...envelope,
        read: options.read,
        version: options.version,
        operations: stamped.operations,
      });
      break;
    }
    case "blocks": {
      const stamped = stampOperations(snapshot, options.operations);
      spaced = stamped.spaced;
      batch = prepareFolioAgentDocumentOperationBatch({
        ...envelope,
        read: options.read,
        operations: stamped.operations,
      });
      break;
    }
    default:
      options satisfies never;
      return panic("Unhandled read proof", { options });
  }
  return summarizeApplyResult({
    result: bridge.applyDocumentOperations(batch),
    normalizations: [...normalizations, ...spaced],
    read: batch.read,
  });
};

const addComment = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.addComment> => {
  const parsed = parseAddCommentInput(args);
  if (!parsed.ok) {
    return fail(parsed.error);
  }
  return ok(
    applyOperations(bridge, { read: "blocks", operations: [parsed.operation] }),
  );
};

/** An operation a document session applied or queued, under the id it was sent with. */
type RecordedOperation = {
  /** The operation as parsed, printed with sorted keys so equal operations print equally. */
  fingerprint: string;
  receipt: FolioDocumentOperationReceipt | undefined;
};

const operationLedgers = new WeakMap<object, Map<string, RecordedOperation>>();

const ledgerOf = (bridge: FolioAgentBridge): Map<string, RecordedOperation> => {
  const session = getOperationSession(bridge);
  const existing = operationLedgers.get(session);
  if (existing !== undefined) return existing;
  const created = new Map<string, RecordedOperation>();
  operationLedgers.set(session, created);
  return created;
};

const canonicalJson = (value: unknown): string => {
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(",")}]`;
  if (isPlainObject(value)) {
    const entries = Object.keys(value)
      .toSorted()
      .map((key) => `${JSON.stringify(key)}:${canonicalJson(value[key])}`);
    return `{${entries.join(",")}}`;
  }
  return JSON.stringify(value) ?? "null";
};

/** An operation this session already settled, resent at `index` of the current call. */
type Replay = {
  index: number;
  id: string;
  receipt: FolioDocumentOperationReceipt | undefined;
};

type PartitionedOperations<Operation> = {
  fresh: Operation[];
  replays: Replay[];
};

/**
 * Split a call into operations to apply and operations the session already
 * applied or queued under the same id. An id resent with a different
 * operation is the caller's mistake, not a retry, and refuses the call.
 */
type OperationFingerprint = (operation: FolioDocumentOperation) => string;

const partitionReplays = <Operation extends FolioDocumentOperation>({
  operations,
  ledger,
  fingerprintOf,
}: {
  operations: readonly Operation[];
  ledger: ReadonlyMap<string, RecordedOperation>;
  fingerprintOf: OperationFingerprint;
}): PartitionedOperations<Operation> | string => {
  const fresh: Operation[] = [];
  const replays: Replay[] = [];
  for (const [index, operation] of operations.entries()) {
    const recorded = ledger.get(operation.id);
    if (recorded === undefined) {
      fresh.push(operation);
      continue;
    }
    if (recorded.fingerprint !== fingerprintOf(operation)) {
      return (
        `operations[${String(index)}].id "${operation.id}" already names a different operation ` +
        "this document applied. Give a new operation a new id, or omit ids to have them generated."
      );
    }
    replays.push({ index, id: operation.id, receipt: recorded.receipt });
  }
  return { fresh, replays };
};

type RecordSettledOptions = {
  ledger: Map<string, RecordedOperation>;
  operations: readonly FolioDocumentOperation[];
  summary: FolioAgentApplyOperationsSummary;
  fingerprintOf: OperationFingerprint;
};

/** Remember what landed. A skipped operation is not recorded, so resending it tries again. */
const recordSettled = ({
  ledger,
  operations,
  summary,
  fingerprintOf,
}: RecordSettledOptions): void => {
  const settled = new Set(
    [...summary.applied, ...summary.queued].map(({ id }) => id),
  );
  for (const operation of operations) {
    if (!settled.has(operation.id)) continue;
    ledger.set(operation.id, {
      fingerprint: fingerprintOf(operation),
      receipt: summary.receipts.find(
        ({ operationId }) => operationId === operation.id,
      ),
    });
  }
};

type WithReplaysOptions = {
  summary: FolioAgentApplyOperationsSummary;
  /** Every operation of the call, in the order the caller sent them. */
  operations: readonly FolioDocumentOperation[];
  replays: readonly Replay[];
};

/**
 * The summary of the operations that ran, with the replayed ones added back:
 * listed under `replayed`, their original receipts restored, and every index
 * restated against the call as sent rather than the subset that ran.
 */
const withReplays = ({
  summary,
  operations,
  replays,
}: WithReplaysOptions): FolioAgentApplyOperationsSummary => {
  if (replays.length === 0) return summary;
  const inputIndex = new Map(operations.map(({ id }, index) => [id, index]));
  const indexOf = (id: string): number =>
    inputIndex.get(id) ??
    panic("A result names an operation the call did not send", { id });
  const receipts: FolioDocumentOperationReceipt[] = [];
  for (const receipt of summary.receipts) {
    receipts.push({ ...receipt, operationIndex: indexOf(receipt.operationId) });
  }
  for (const { index, receipt } of replays) {
    if (receipt !== undefined)
      receipts.push({ ...receipt, operationIndex: index });
  }
  return {
    ...summary,
    replayed: replays.map(({ id }) => ({ id })),
    receipts: receipts.toSorted(
      (left, right) => left.operationIndex - right.operationIndex,
    ),
    issues: summary.issues.map((issue) => {
      const index = indexOf(issue.operationId);
      return {
        ...issue,
        operationIndex: index,
        path: `$.operations[${index}]` as const,
      };
    }),
  };
};

/**
 * A version-pinned batch is compared against the bridge's document version
 * BEFORE any operation is applied or queued: an approval that runs after
 * the document moved on skips as a whole instead of landing half of its
 * edits on a document the model never saw. A surface without a version
 * notion cannot honour the pin and refuses rather than guessing.
 */
const suggestChanges = (
  args: unknown,
  bridge: FolioAgentBridge,
  options: FolioAgentToolOptions,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.suggestChanges> => {
  const parsed = parseSuggestChangesInput(args, options.suggestChanges);
  if (!parsed.ok) {
    return fail(parsed.error);
  }
  if (parsed.read === "document" && !bridge.getDocumentVersion) {
    return fail(
      "This editor surface cannot verify `documentVersion`; it has no document version to compare against.",
    );
  }
  const scoped =
    parsed.story === undefined ? bridge : bridge.forStory?.(parsed.story);
  if (scoped === undefined) {
    return fail("This editor surface cannot edit a header or footer story.");
  }
  if (scoped === null) {
    return fail("The requested story was not found; run list_stories again.");
  }
  const fingerprintOf: OperationFingerprint = (operation) =>
    canonicalJson({ story: parsed.story, operation });
  const ledger = ledgerOf(bridge);
  const settle = <Operation extends FolioDocumentOperation>(
    operations: readonly Operation[],
    applyFresh: (fresh: Operation[]) => FolioAgentApplyOperationsSummary,
  ): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.suggestChanges> => {
    const partitioned = partitionReplays({ operations, ledger, fingerprintOf });
    if (typeof partitioned === "string") return fail(partitioned);
    const { fresh, replays } = partitioned;
    const summary =
      fresh.length === 0
        ? summarizeApplyResult({
            result: {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              applied: [],
              skipped: [],
              issues: [],
              receipts: [],
            },
            normalizations: parsed.normalizations,
            read: parsed.read,
          })
        : applyFresh(fresh);
    recordSettled({ ledger, operations: fresh, summary, fingerprintOf });
    return ok(withReplays({ summary, operations, replays }));
  };
  const envelope = {
    ...(parsed.existingRevisions !== undefined && {
      existingRevisions: parsed.existingRevisions,
    }),
    normalizations: parsed.normalizations,
  };
  switch (parsed.read) {
    case "document":
      return settle(parsed.operations, (fresh) =>
        applyOperations(scoped, {
          ...envelope,
          read: parsed.read,
          version: parsed.version,
          operations: fresh,
        }),
      );
    case "blocks":
      return settle(parsed.operations, (fresh) =>
        applyOperations(scoped, {
          ...envelope,
          read: parsed.read,
          operations: fresh,
        }),
      );
    default:
      parsed satisfies never;
      return panic("Unhandled read proof", { parsed });
  }
};

const replyComment = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.replyComment> => {
  if (!isPlainObject(args)) {
    return fail(
      "reply_comment expects an object with `commentId` and `text` strings.",
    );
  }
  const commentId = args["commentId"];
  const text = args["text"];
  if (!isNonEmptyString(commentId)) {
    return fail("reply_comment requires a non-empty string `commentId`.");
  }
  if (!isNonEmptyString(text)) {
    return fail("reply_comment requires a non-empty string `text`.");
  }
  if (text.length > MAX_OPERATION_TEXT_LENGTH) {
    return fail(explainTextTooLong("reply_comment's `text`", text.length));
  }
  const decodedHandlers = getDecodedCommentHandlers(bridge);
  if (decodedHandlers === undefined) {
    const replied = bridge.replyToComment(commentId, text);
    return replied
      ? ok({ replied: true })
      : fail(`No comment with id "${commentId}" was found.`);
  }
  const decodedCommentId = decodeCommentId(commentId);
  if (decodedCommentId === null) {
    return fail(
      "reply_comment's `commentId` must be a comment id from `read_comments`.",
    );
  }
  const replied = decodedHandlers.replyToComment(decodedCommentId, text);
  if (!replied) {
    return fail(`No comment with id "${commentId}" was found.`);
  }
  return ok({ replied: true });
};

const resolveComment = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.resolveComment> => {
  if (!isPlainObject(args)) {
    return fail("resolve_comment expects an object with a `commentId` string.");
  }
  const commentId = args["commentId"];
  const reopen = args["reopen"];
  if (!isNonEmptyString(commentId)) {
    return fail("resolve_comment requires a non-empty string `commentId`.");
  }
  if (reopen !== undefined && typeof reopen !== "boolean") {
    return fail("resolve_comment's `reopen` must be a boolean when provided.");
  }
  const resolved = reopen !== true;
  const decodedHandlers = getDecodedCommentHandlers(bridge);
  if (decodedHandlers === undefined) {
    const changed = bridge.resolveComment(commentId, resolved);
    return changed
      ? ok({ resolved })
      : fail(`No comment with id "${commentId}" was found.`);
  }
  const decodedCommentId = decodeCommentId(commentId);
  if (decodedCommentId === null) {
    return fail(
      "resolve_comment's `commentId` must be a comment id from `read_comments`.",
    );
  }
  const changed = decodedHandlers.resolveComment(decodedCommentId, resolved);
  if (!changed) {
    return fail(`No comment with id "${commentId}" was found.`);
  }
  return ok({ resolved });
};

const readPage = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readPage> => {
  if (!bridge.getPageText) {
    return fail(
      "This editor surface does not support read_page (no live paginated view).",
    );
  }
  const page = isPlainObject(args) ? args["page"] : undefined;
  if (typeof page !== "number" || !Number.isInteger(page) || page < 1) {
    return fail("read_page requires an integer `page` >= 1.");
  }
  const pageCount = bridge.getPageCount?.();
  if (pageCount !== undefined && page > pageCount) {
    return fail(
      `read_page's \`page\` (${page}) exceeds the document's page count (${pageCount}).`,
    );
  }
  return ok({
    page,
    ...(pageCount !== undefined && { totalPages: pageCount }),
    text: bridge.getPageText(page),
  });
};

const readSelection = (
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.readSelection> => {
  if (!bridge.getSelectionText) {
    return fail(
      "This editor surface does not support read_selection (no live selection).",
    );
  }
  return ok({ text: bridge.getSelectionText() });
};

const scrollToBlock = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.scrollToBlock> => {
  if (!bridge.scrollToBlock) {
    return fail(
      "This editor surface does not support scroll_to_block (no live editor view).",
    );
  }
  const blockId = isPlainObject(args) ? args["blockId"] : undefined;
  if (!isNonEmptyString(blockId)) {
    return fail("scroll_to_block requires a non-empty string `blockId`.");
  }
  return ok({ scrolled: bridge.scrollToBlock(blockId) });
};

const showInDocument = (
  args: unknown,
  bridge: FolioAgentBridge,
): FolioToolCallResultFor<typeof FOLIO_AGENT_TOOL_NAMES.showInDocument> => {
  if (!bridge.showInDocument) {
    return fail(
      "This editor surface does not support show_in_document (no live editor view).",
    );
  }
  if (!isPlainObject(args)) {
    return fail(
      "show_in_document expects exactly one of `blockId` or `range`.",
    );
  }
  const blockId = args["blockId"];
  const rawRange = args["range"];
  if ((blockId === undefined) === (rawRange === undefined)) {
    return fail(
      "show_in_document requires exactly one of `blockId` or `range`.",
    );
  }
  if (blockId !== undefined) {
    if (!isNonEmptyString(blockId)) {
      return fail("show_in_document's `blockId` must be a non-empty string.");
    }
    return ok({
      shown: bridge.showInDocument({ type: "block", story: "main", blockId }),
    });
  }
  const range = decodeMainStoryTextRangeHandle(rawRange);
  if (range === null) {
    return fail("show_in_document's `range` must be copied from find_text.");
  }
  return ok({ shown: bridge.showInDocument(range) });
};

type FolioAgentToolHandlers = {
  [Name in FolioAgentToolName]: (
    args: unknown,
    bridge: FolioAgentBridge,
    options: FolioAgentToolOptions,
  ) => FolioToolCallResultFor<Name>;
};

const TOOL_HANDLERS = {
  [FOLIO_AGENT_TOOL_NAMES.readDocument]: (_args, bridge) =>
    readDocument(bridge),
  [FOLIO_AGENT_TOOL_NAMES.getDocumentOutline]: getDocumentOutline,
  [FOLIO_AGENT_TOOL_NAMES.readSection]: readSection,
  [FOLIO_AGENT_TOOL_NAMES.listStories]: (_args, bridge) =>
    bridge.listStories
      ? ok(bridge.listStories())
      : fail("This editor surface does not support story discovery."),
  [FOLIO_AGENT_TOOL_NAMES.readStory]: readStory,
  [FOLIO_AGENT_TOOL_NAMES.findText]: (args, bridge) => findText(args, bridge),
  [FOLIO_AGENT_TOOL_NAMES.readComments]: readComments,
  [FOLIO_AGENT_TOOL_NAMES.readChanges]: (_args, bridge) =>
    ok(bridge.getChanges()),
  [FOLIO_AGENT_TOOL_NAMES.addComment]: addComment,
  [FOLIO_AGENT_TOOL_NAMES.suggestChanges]: suggestChanges,
  [FOLIO_AGENT_TOOL_NAMES.replyComment]: replyComment,
  [FOLIO_AGENT_TOOL_NAMES.resolveComment]: resolveComment,
  [FOLIO_AGENT_TOOL_NAMES.readPage]: readPage,
  [FOLIO_AGENT_TOOL_NAMES.readSelection]: (_args, bridge) =>
    readSelection(bridge),
  [FOLIO_AGENT_TOOL_NAMES.scrollToBlock]: scrollToBlock,
  [FOLIO_AGENT_TOOL_NAMES.showInDocument]: showInDocument,
} satisfies FolioAgentToolHandlers;

const isFolioAgentToolName = (name: string): name is FolioAgentToolName =>
  Object.hasOwn(TOOL_HANDLERS, name);
