import {
  APPLY_MODE_RULE,
  REVISION_STAMP_RULE,
} from "@stll/folio-core/ai-edits/reviewerOptions";
import type {
  FolioAIEditApplyMode,
  FolioDocumentOperationBatch,
  FolioDocxReviewer,
  FolioReviewComment,
  FolioReviewCommentReply,
  FolioRevisionStamp,
} from "@stll/folio-core/server";
import {
  assertFolioOptions,
  type FolioOptionFields,
  type FolioOptionsSpec,
  optionalOption,
  valueRule,
} from "@stll/folio-core/strict-options";

import type { FolioAgentBridge } from "../bridge";
import {
  registerDecodedCommentHandlers,
  registerOperationSession,
} from "../bridge";
import { decodeCommentId } from "../codecs";
import type { FolioAgentComment, FolioAgentCommentReply } from "../types";
import { toAgentChange, unverifiedDocumentRead } from "./shared";

/** Options for {@link createReviewerBridge}. */
export type CreateReviewerBridgeOptions = {
  /** `"tracked-changes"` (default) produces ins/del redlines; `"direct"` edits in place. */
  mode?: FolioAIEditApplyMode;
  /**
   * Fixed provenance for what this bridge authors: revisions and comments
   * take its date and allocate ids from its seed, and replies take its date.
   * For a bridge that applies one batch (a file transaction); a second batch
   * would allocate from the same seed. Omit to use the wall clock.
   */
  revisionStamp?: FolioRevisionStamp;
  /**
   * The host's version of the document as the reviewer holds it now (a file
   * version read under the lock the batch applies in). A batch pinned to it
   * needs no block content hashes; one pinned to another version is refused.
   * It must return a different version once the reviewer has changed.
   */
  getDocumentVersion?: () => string;
};

const FUNCTION_OPTION_RULE = valueRule(
  "a function",
  (value) => typeof value === "function",
);

const REVIEWER_BRIDGE_OPTIONS = {
  entry: "createReviewerBridge",
  fields: {
    mode: optionalOption(APPLY_MODE_RULE),
    revisionStamp: optionalOption(REVISION_STAMP_RULE),
    getDocumentVersion: optionalOption(FUNCTION_OPTION_RULE),
  } as const satisfies FolioOptionFields<CreateReviewerBridgeOptions>,
} as const satisfies FolioOptionsSpec;

const toAgentCommentReply = (
  reply: FolioReviewCommentReply,
): FolioAgentCommentReply => ({
  id: String(reply.id),
  author: reply.author,
  text: reply.text,
});

const toAgentComment = (comment: FolioReviewComment): FolioAgentComment => ({
  id: String(comment.id),
  author: comment.author,
  text: comment.text,
  resolved: comment.done,
  blockId: comment.blockId,
  quote: comment.anchoredText,
  replies: comment.replies.map(toAgentCommentReply),
});

/**
 * Build a {@link FolioAgentBridge} over a headless {@link FolioDocxReviewer}
 * (`@stll/folio-core/server`). A headless document has no live page, selection,
 * or scroll surface, so `read_page`, `read_selection`, and `scroll_to_block` report an
 * unsupported-capability error via {@link executeFolioToolCall} on this
 * bridge.
 */
export const createReviewerBridge = (
  reviewer: FolioDocxReviewer,
  options: CreateReviewerBridgeOptions = {},
): FolioAgentBridge => {
  assertFolioOptions(REVIEWER_BRIDGE_OPTIONS, options);
  const mode = options.mode ?? "tracked-changes";
  const { revisionStamp, getDocumentVersion } = options;
  const applyOptions = revisionStamp === undefined ? {} : { revisionStamp };
  const replyDate =
    revisionStamp === undefined ? {} : { date: revisionStamp.date };

  const withMode = (batch: FolioDocumentOperationBatch) =>
    batch.mode === undefined ? { ...batch, mode } : batch;
  const operationOptions = {
    ...applyOptions,
    undefinedReferences: "refuse",
  } as const;
  const registerBridge = (bridge: FolioAgentBridge) => {
    registerOperationSession(bridge, reviewer);
    return registerDecodedCommentHandlers(bridge, {
      replyToComment: ({ numeric }, text) =>
        reviewer.replyTo(numeric, { text, ...replyDate }) !== null,
      resolveComment: ({ raw }, resolved) =>
        reviewer.resolveComment(raw, { resolved }),
    });
  };
  const bridge: FolioAgentBridge = {
    snapshot: () => reviewer.snapshot(),
    documentOperationMode: mode,
    ...(getDocumentVersion !== undefined && { getDocumentVersion }),
    applyDocumentOperations: (proof) =>
      unverifiedDocumentRead(proof, getDocumentVersion) ??
      // The read holds, so the live document is the one the batch was read from.
      reviewer.applyDocumentOperations(withMode(proof.batch), {
        ...operationOptions,
        snapshot: reviewer.snapshot(),
      }),
    undoDocumentOperations: (undoHandle) =>
      reviewer.undoDocumentOperations(undoHandle),
    getComments: () => reviewer.getComments().map(toAgentComment),
    getChanges: () => reviewer.getChanges().map(toAgentChange),
    listStories: () => reviewer.listStories(),
    readStory: (handle) => reviewer.readStory(handle),
    forStory: (story) => {
      const snapshot = reviewer.snapshotStory(story);
      if (snapshot === null) return null;
      return registerBridge({
        ...bridge,
        snapshot: () => snapshot,
        applyDocumentOperations: (proof) =>
          unverifiedDocumentRead(proof, getDocumentVersion) ??
          reviewer.applyDocumentOperationsToStory({
            ...operationOptions,
            story,
            batch: withMode(proof.batch),
            snapshot,
          }),
      });
    },
    replyToComment: (commentId, text) => {
      const decoded = decodeCommentId(commentId);
      return (
        decoded !== null &&
        reviewer.replyTo(decoded.numeric, { text, ...replyDate }) !== null
      );
    },
    resolveComment: (commentId, resolved) => {
      const decoded = decodeCommentId(commentId);
      return (
        decoded !== null && reviewer.resolveComment(decoded.raw, { resolved })
      );
    },
  };
  return registerBridge(bridge);
};
