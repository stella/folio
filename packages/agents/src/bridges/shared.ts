import { panic } from "better-result";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperationResult,
  type FolioGuardedDocumentOperationBatch,
  type FolioReviewChange,
  getFolioDocumentOperationIssues,
  parseBlockGuardedFolioDocumentOperationBatch,
} from "@stll/folio-core/server";

import type { FolioAgentChange } from "../types";

/**
 * A built-in bridge's refusal of a batch pinned to a document version it
 * cannot confirm is the live one, every operation skipped with
 * `documentVersionMismatch`; `null` when the read holds. Checked here, in the
 * call that applies, so a direct caller, typed or not, gets the check the
 * executor makes: a `blocks` read that leaves a guarded operation without its
 * content hash throws as the parser does.
 */
export const unverifiedDocumentRead = (
  proof: FolioGuardedDocumentOperationBatch,
  getDocumentVersion: (() => string) | undefined,
): FolioDocumentOperationResult | null => {
  switch (proof.read) {
    case "blocks":
      parseBlockGuardedFolioDocumentOperationBatch(proof.batch);
      return null;
    case "document": {
      if (
        getDocumentVersion !== undefined &&
        typeof proof.version === "string" &&
        getDocumentVersion() === proof.version
      )
        return null;
      const { operations } = proof.batch;
      const skipped = operations.map(({ id }) => ({
        id,
        reason: "documentVersionMismatch" as const,
      }));
      return {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        status: "rejected",
        applied: [],
        skipped,
        issues: getFolioDocumentOperationIssues(operations, skipped),
        receipts: [],
        paragraphs: [],
        undoHandle: null,
      };
    }
    default:
      proof satisfies never;
      return panic("Unhandled read proof", { proof });
  }
};

/**
 * Map a core {@link FolioReviewChange} — from `FolioDocxReviewer.getChanges`
 * (headless bridge, `bridges/reviewer.ts`) or `DocxEditorRef.getTrackedChanges`
 * (live-editor bridge, `bridges/editor-ref.ts`) — to the tool-facing
 * {@link FolioAgentChange} shape. Both bridges read the same underlying
 * tracked-change record (`getTrackedChangesFromDoc` in
 * `@stll/folio-core/ai-edits`), so they share this one mapping instead of
 * drifting into two subtly different shapes.
 */
export const toAgentChange = (change: FolioReviewChange): FolioAgentChange => ({
  id: String(change.id),
  type: change.type,
  author: change.author,
  text: change.text,
  blockId: change.blockId,
  part: change.part,
  ...(change.type === "unsupported" && { element: change.element }),
});
