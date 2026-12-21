import type {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  FolioAIDiagnosticBlock,
  FolioAIParagraphBlock,
  FolioAITextRangeHandle,
  FolioDocumentOperationIssue,
  FolioDocumentOperationParagraph,
  FolioDocumentOperationReadProof,
  FolioDocumentOperationReceipt,
  FolioDocumentOutlineEntry,
  FolioDocumentSectionHandle,
  FolioDocumentStoryHandle,
  FolioReviewChange,
} from "@stll/folio-core/server";

/**
 * Provider-neutral tool-layer types. `FolioAgentToolDefinition` describes a
 * tool the same way every model provider ends up wanting it described (name +
 * prose description + a JSON-Schema-shaped input schema); `providers.ts` maps
 * that single shape onto each SDK's own tool-definition envelope.
 */

declare const folioAgentToolDefinitionBrand: unique symbol;

export type FolioAgentJsonObjectSchema = {
  readonly type: "object";
  readonly properties: Record<string, unknown>;
  readonly required: readonly string[];
  readonly additionalProperties: false;
} & Record<string, unknown>;

/** Every tool name this package exposes, as a stable string union (no enums). */
export const FOLIO_AGENT_TOOL_NAMES = {
  readDocument: "read_document",
  getDocumentOutline: "get_document_outline",
  readSection: "read_section",
  listStories: "list_stories",
  readStory: "read_story",
  findText: "find_text",
  readComments: "read_comments",
  readChanges: "read_changes",
  addComment: "add_comment",
  suggestChanges: "suggest_changes",
  replyComment: "reply_comment",
  resolveComment: "resolve_comment",
  readPage: "read_page",
  readSelection: "read_selection",
  scrollToBlock: "scroll_to_block",
  showInDocument: "show_in_document",
} as const;

export type FolioAgentToolName =
  (typeof FOLIO_AGENT_TOOL_NAMES)[keyof typeof FOLIO_AGENT_TOOL_NAMES];

/**
 * A provider-neutral tool definition: name, an LLM-facing description (when to
 * call it, what it returns), and a JSON-Schema (draft-07-ish) object schema for
 * its arguments. `providers.ts` maps a list of these onto Anthropic's or
 * OpenAI's tool-definition shape.
 */
export type FolioAgentToolDefinition = {
  name: FolioAgentToolName;
  description: string;
  inputSchema: Record<string, unknown>;
};

export type FolioAgentTypedToolDefinition<
  TName extends FolioAgentToolName = FolioAgentToolName,
  TInput = unknown,
  TOutput = unknown,
  TSchema extends FolioAgentJsonObjectSchema = FolioAgentJsonObjectSchema,
> = FolioAgentToolDefinition & {
  readonly name: TName;
  readonly inputSchema: TSchema;
  readonly [folioAgentToolDefinitionBrand]?: {
    readonly input: TInput;
    readonly output: TOutput;
  };
};

/**
 * Result of executing one tool call. `ok: false` covers every EXPECTED failure
 * (bad arguments, an unknown tool, a capability the bridge does not support, a
 * domain-level skip) — never throw for these, since the whole point is to feed
 * the reason back to the model so it can retry or adjust. `executeFolioToolCall`
 * is the only boundary layer allowed to catch an unexpected throw and fold it
 * into this shape too.
 */
export type FolioToolCallResult<TResult = unknown> =
  { ok: true; result: TResult } | { ok: false; error: string };

/**
 * One document block as exposed to a model. Paragraph blocks carry authored
 * numbering state; diagnostics have no paragraph numbering fields.
 */
type FolioAgentBlockFields = {
  blockId: string;
  /**
   * `heading`, `listItem` or `paragraph`. A numbered heading (`1. Scope`) is a
   * `heading` with its number in `displayLabel`.
   */
  text: string;
  /**
   * What the document shows beside the text: the list or heading number
   * (`2.1.`, `a)`, `•`), or an unnumbered heading's style id (`Heading1`).
   */
  displayLabel?: string;
  /** One-based heading level, on headings. */
  headingLevel?: number;
};

export type FolioAgentBlock =
  | (FolioAgentBlockFields & {
      kind: FolioAIParagraphBlock["kind"];
      /**
       * This block's content hash at read time (128 bits, 32 lowercase hex
       * digits; not a digest): its text and everything else deleting or
       * rewriting it would lose, such as images, fields, note references,
       * comments and bookmarks. Echo it back as
       * `precondition.blockContentHash` on an operation targeting this block,
       * so the apply call is refused if the block changed since this read.
       */
      blockContentHash: string;
      /** Exact authored numbering state; `inherit` means no direct override. */
      statedNumbering: FolioAIParagraphBlock["statedNumbering"];
      /** Effective numbering instance and zero-based level, when in a list. */
      listReference?: NonNullable<FolioAIParagraphBlock["listReference"]>;
    })
  | (FolioAgentBlockFields & { kind: FolioAIDiagnosticBlock["kind"] });

/** One main-story `find_text` match. Existing consumers can keep using its block and range directly. */
export type FolioAgentTextMatch = {
  /** Present on results from the current executor; optional for source compatibility with older hosts. */
  type?: "main";
  story?: { type: "main" };
  blockId: string;
  /** Content hash of the whole containing block, as on a paragraph `FolioAgentBlock`. */
  blockContentHash: string;
  /** Stable handle that can be passed directly to `show_in_document` or a range operation. */
  range: FolioAITextRangeHandle;
  /** 0-based index of this occurrence within its block. */
  occurrenceInBlock: number;
  /** Real rendered page when a live paginated surface supplies it. */
  page?: number;
  context: string;
};

export type FolioAgentStoryTextMatch = {
  type: "story";
  story: Exclude<FolioDocumentStoryHandle, { type: "main" }>;
  startOffset: number;
  endOffset: number;
  /** 0-based index of this occurrence within the story. */
  occurrenceInStory: number;
  context: string;
};

export type FolioAgentOutlineEntry = FolioDocumentOutlineEntry & {
  page?: number;
};

export type FolioAgentDocumentOutline = {
  sections: FolioAgentOutlineEntry[];
  totalSections: number;
  truncated: boolean;
};

export type FolioAgentSectionRead = {
  handle: FolioDocumentSectionHandle;
  heading: FolioDocumentOutlineEntry;
  blocks: FolioAgentBlock[];
  totalBlocks: number;
  truncated: boolean;
  nextAfterBlockId?: string;
};

/**
 * Result of {@link FOLIO_AGENT_TOOL_NAMES.findText}. `matches` is capped at a
 * fixed limit; when the query has more hits than that, `truncated` is `true`
 * and `totalMatches` reports the real count so the model knows to narrow the
 * query instead of assuming it saw everything.
 */
export type FolioAgentFindTextResult = {
  matches: FolioAgentTextMatch[];
  truncated: boolean;
  totalMatches: number;
};

export type FolioAgentStoryFindTextResult = {
  matches: FolioAgentStoryTextMatch[];
  truncated: boolean;
  totalMatches: number;
};

export type FolioAgentScopedFindTextResult =
  FolioAgentFindTextResult | FolioAgentStoryFindTextResult;

/** One reply within a comment thread. */
export type FolioAgentCommentReply = {
  id: string;
  author: string;
  text: string;
};

/**
 * A comment thread, shaped to match what {@link FolioDocxReviewer.getComments}
 * (from `@stll/folio-core/server`) returns, minus fields a tool-calling model
 * has no use for (raw dates). `resolved` mirrors the underlying model's
 * `done` flag; `quote` mirrors `anchoredText` (the text the comment is
 * attached to, empty when unavailable).
 */
export type FolioAgentComment = {
  id: string;
  author: string;
  text: string;
  resolved: boolean;
  blockId: string | null;
  quote: string;
  replies: FolioAgentCommentReply[];
};

/** A pending tracked change, shaped to match {@link FolioDocxReviewer.getChanges}. */
export type FolioAgentChange = {
  id: string;
  type: FolioReviewChange["type"];
  author: string;
  text: string;
  blockId: string | null;
  /** The part of the document it stands in. */
  part: FolioReviewChange["part"];
  /**
   * The element recording an `unsupported` change, which no decision
   * reaches: the document keeps it as it is.
   */
  element?: string;
};

/** Filter for {@link FOLIO_AGENT_TOOL_NAMES.readComments}. */
export type FolioAgentCommentFilter = "all" | "open" | "resolved";

/**
 * One lenient-decoding step the parser took on a tool call's arguments
 * (a `kind` key read as `type`, an operation supplied as a JSON string, a
 * stray property dropped). Reported back to the model so sloppy calls
 * still succeed without the normalisation going unnoticed.
 */
export type FolioAgentInputNormalization = {
  /** Where in the arguments, e.g. `operations[2].kind`. */
  path: string;
  message: string;
};

/** Result of {@link FOLIO_AGENT_TOOL_NAMES.addComment} / `suggest_changes`. */
export type FolioAgentApplyOperationsSummary = {
  version: typeof FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION;
  /**
   * The read proof checked before applying: `document` when the pinned
   * document version matched the live one, `blocks` when each operation
   * that removes or rewrites a block carried that block's content hash.
   */
  read: FolioDocumentOperationReadProof["read"];
  /**
   * Every paragraph of the call's story whose `blockContentHash` changed or
   * that appeared, with the hash it has now. A hash read earlier for a
   * paragraph not listed is still current; a removed paragraph is not listed.
   * Echo these as `precondition.blockContentHash` to chain the next call.
   */
  paragraphs: Omit<FolioDocumentOperationParagraph, "story">[];
  applied: { id: string }[];
  /** Operations a host review-queue bridge accepted for later human review instead of applying. */
  queued: { id: string }[];
  /**
   * Operations this document already applied or queued under the same id and
   * the same content, resent (a retry after a lost response, say). Nothing
   * runs again; their original receipts are in `receipts`.
   */
  replayed: { id: string }[];
  skipped: { id: string; reason: string }[];
  issues: FolioDocumentOperationIssue[];
  receipts: FolioDocumentOperationReceipt[];
  normalizations: FolioAgentInputNormalization[];
};
