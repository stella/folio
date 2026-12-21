/**
 * `parseSuggestChangesInput` / `parseAddCommentInput` unit tests: the
 * validation rules `execute.ts`'s `suggest_changes` / `add_comment` tools run
 * before applying anything, exercised directly here (no bridge, no
 * document) so a host with its own review-queue UX can trust these are the
 * canonical rules. Expectations mirror `execute.test.ts`'s
 * `suggest_changes` / `add_comment` cases, since `execute.ts` now delegates
 * to these same functions.
 */

import { describe, expect, test } from "bun:test";

import {
  type FolioGuardedDocumentOperation,
  InvalidFolioDocumentOperationBatchError,
  parseBlockGuardedFolioDocumentOperationBatch,
} from "@stll/folio-core/server";

import {
  MAX_TOTAL_OPERATION_TEXT_LENGTH,
  parseAddCommentInput,
  parseSuggestChangesInput,
  prepareFolioAgentDocumentOperationBatch,
} from "./parse";
import { SUGGEST_CHANGES_OPERATION_TYPES } from "./tools";

/** A block content hash a parse-only call names; no document stands behind it. */
const READ_HASH = "1a2b3000000000000000000000000000";

/** Ids the parser mints for unnamed operations: a per-call nonce plus the 1-based index. */
const MINTED_FIRST_ID = expect.stringMatching(/^op-[0-9a-f-]{36}-1$/);

describe("parseAddCommentInput", () => {
  test("valid input builds a commentOnBlock operation", () => {
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "Please clarify.",
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operation).toEqual({
      id: "comment-1",
      type: "commentOnBlock",
      blockId: "b1",
      comment: { text: "Please clarify." },
    });
  });

  test("valid input with a quote includes it on the operation", () => {
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "note",
      quote: "the quoted text",
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operation).toMatchObject({ quote: "the quoted text" });
  });

  test("valid input with a precondition includes it on the operation", () => {
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "note",
      precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operation).toMatchObject({
      precondition: { blockContentHash: "1a2b3000000000000000000000000000" },
    });
  });

  test("rejects a malformed precondition", () => {
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "note",
      precondition: { blockContentHash: "not-a-hash" },
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("precondition.blockContentHash");
  });

  test("rejects non-object args", () => {
    const result = parseAddCommentInput("not an object");
    expect(result.ok).toBe(false);
  });

  test("rejects a missing blockId", () => {
    const result = parseAddCommentInput({ text: "note" });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("blockId");
  });

  test("rejects a missing text", () => {
    const result = parseAddCommentInput({ blockId: "b1" });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("text");
  });

  test("rejects a non-string quote", () => {
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "note",
      quote: 42,
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("quote");
  });

  test("rejects text over the length cap", () => {
    const tooLong = "x".repeat(100_001);
    const result = parseAddCommentInput({ blockId: "b1", text: tooLong });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("100,000-character limit");
  });

  test("rejects quote over the length cap", () => {
    const tooLong = "x".repeat(100_001);
    const result = parseAddCommentInput({
      blockId: "b1",
      text: "fine",
      quote: tooLong,
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("100,000-character limit");
  });
});

describe("parseSuggestChangesInput", () => {
  test("valid commentOnRange operation preserves the selected range", () => {
    const range = {
      type: "textRange",
      story: "main",
      blockId: "b1",
      startOffset: 0,
      endOffset: 4,
      selectedTextHash: "h123",
    };
    const result = parseSuggestChangesInput({
      operations: [{ type: "commentOnRange", range, comment: "Review this" }],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations).toEqual([
      {
        id: MINTED_FIRST_ID,
        type: "commentOnRange",
        range,
        comment: { text: "Review this" },
      },
    ]);
  });

  test("valid replaceRange operation preserves the handle returned by find_text", () => {
    const range = {
      type: "textRange",
      story: "main",
      blockId: "b1",
      startOffset: 7,
      endOffset: 13,
      selectedTextHash: "h123",
    };
    const result = parseSuggestChangesInput({
      operations: [{ type: "replaceRange", range, replace: "done" }],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations).toEqual([
      { id: MINTED_FIRST_ID, type: "replaceRange", range, replace: "done" },
    ]);
  });

  test("valid replaceInBlock operation is parsed with an auto-generated id", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "replaceInBlock",
          blockId: "b1",
          find: "Heading",
          replace: "Intro",
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations).toEqual([
      {
        id: MINTED_FIRST_ID,
        type: "replaceInBlock",
        blockId: "b1",
        find: "Heading",
        replace: "Intro",
      },
    ]);
  });

  test("a caller-supplied precondition is attached to the operation", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "replaceInBlock",
          blockId: "b1",
          find: "Heading",
          replace: "Intro",
          precondition: {
            blockContentHash: "1a2b3000000000000000000000000000",
          },
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations[0]?.precondition).toEqual({
      blockContentHash: "1a2b3000000000000000000000000000",
    });
  });

  test("rejects a precondition with a malformed blockContentHash", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "replaceInBlock",
          blockId: "b1",
          find: "Heading",
          replace: "Intro",
          precondition: { blockContentHash: "not-a-hash" },
        },
      ],
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("precondition.blockContentHash");
  });

  test("a caller-supplied id is preserved instead of the auto-generated one", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          id: "custom-1",
          type: "deleteBlock",
          precondition: { blockContentHash: READ_HASH },
          blockId: "b1",
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations[0]?.id).toBe("custom-1");
  });

  test("a tracked table-row insertion accepts position and initial cell text", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "insertTableRow",
          blockId: "cell-1",
          position: "before",
          cellTexts: ["First", "Second"],
        },
      ],
    });
    expect(result).toEqual({
      ok: true,
      read: "blocks",
      normalizations: [],
      operations: [
        {
          id: MINTED_FIRST_ID,
          type: "insertTableRow",
          blockId: "cell-1",
          position: "before",
          cellTexts: ["First", "Second"],
        },
      ],
    });
  });

  test("a tracked table-column insertion accepts position and initial cell text", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "insertTableColumn",
          blockId: "cell-1",
          position: "before",
          cellTexts: ["First", "Second"],
        },
      ],
    });
    expect(result).toEqual({
      ok: true,
      read: "blocks",
      normalizations: [],
      operations: [
        {
          id: MINTED_FIRST_ID,
          type: "insertTableColumn",
          blockId: "cell-1",
          position: "before",
          cellTexts: ["First", "Second"],
        },
      ],
    });
  });

  test("a tracked table-column deletion preserves the target block", () => {
    const result = parseSuggestChangesInput({
      operations: [{ type: "deleteTableColumn", blockId: "cell-1" }],
    });
    expect(result).toEqual({
      ok: true,
      read: "blocks",
      normalizations: [],
      operations: [
        { id: MINTED_FIRST_ID, type: "deleteTableColumn", blockId: "cell-1" },
      ],
    });
  });

  test("a tracked table-row insertion rejects invalid cell text", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "insertTableRow",
          blockId: "cell-1",
          cellTexts: ["First", 2],
        },
      ],
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("cellTexts[1]");
  });

  test("a tracked table-row insertion rejects an oversized cell list", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "insertTableRow",
          blockId: "cell-1",
          cellTexts: Array.from({ length: 257 }, () => ""),
        },
      ],
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("256-cell limit");
  });

  test("a tracked table-row deletion preserves the target block", () => {
    const result = parseSuggestChangesInput({
      operations: [{ type: "deleteTableRow", blockId: "cell-1" }],
    });
    expect(result).toEqual({
      ok: true,
      read: "blocks",
      normalizations: [],
      operations: [
        { id: MINTED_FIRST_ID, type: "deleteTableRow", blockId: "cell-1" },
      ],
    });
  });

  test("an optional comment attaches a review comment to the operation", () => {
    const result = parseSuggestChangesInput({
      operations: [
        {
          type: "deleteBlock",
          precondition: { blockContentHash: READ_HASH },
          blockId: "b1",
          comment: "why this edit",
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) {
      throw new Error("expected ok:true");
    }
    expect(result.operations[0]).toMatchObject({
      comment: { text: "why this edit" },
    });
  });

  test("rejects a missing operations array", () => {
    const result = parseSuggestChangesInput({});
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("operations");
  });

  test("rejects an empty operations array", () => {
    const result = parseSuggestChangesInput({ operations: [] });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("empty");
  });

  test("rejects an operations array over the per-call cap", () => {
    const operations = Array.from({ length: 51 }, (_, i) => ({
      type: "replaceInBlock",
      blockId: `block-${i}`,
      find: "x",
      replace: "y",
    }));
    const result = parseSuggestChangesInput({ operations });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("50-operation limit");
  });

  test("rejects a batch whose combined text exceeds the aggregate budget even though every field is within its own per-field cap", () => {
    // Regression guard for the aggregate text budget: each `text` field alone
    // is under MAX_OPERATION_TEXT_LENGTH (100,000) and the batch is under the
    // 50-operation cap, but the SUM (21 * 100,000 = 2,100,000) exceeds
    // MAX_TOTAL_OPERATION_TEXT_LENGTH. Without this aggregate check a batch
    // shaped like this (or a much larger one using cellTexts arrays) could
    // still push an unbounded total into the tracked-changes engine in one
    // suggest_changes call.
    const nearCapText = "x".repeat(100_000);
    const operations = Array.from({ length: 21 }, (_, i) => ({
      type: "replaceBlock",
      precondition: { blockContentHash: READ_HASH },
      blockId: `block-${i}`,
      text: nearCapText,
    }));

    const result = parseSuggestChangesInput({ operations });

    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("aggregate limit");
  });

  test("accepts a batch whose combined text stays within the aggregate budget", () => {
    const okText = "x".repeat(50_000);
    const operations = Array.from({ length: 10 }, (_, i) => ({
      type: "replaceBlock",
      precondition: { blockContentHash: READ_HASH },
      blockId: `block-${i}`,
      text: okText,
    }));
    expect(10 * 50_000).toBeLessThan(MAX_TOTAL_OPERATION_TEXT_LENGTH);

    const result = parseSuggestChangesInput({ operations });

    expect(result.ok).toBe(true);
  });

  test("rejects an unknown operation type", () => {
    const result = parseSuggestChangesInput({
      operations: [{ type: "notARealType", blockId: "b1" }],
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("type");
  });

  test("rejects a replaceInBlock operation missing find/replace", () => {
    const result = parseSuggestChangesInput({
      operations: [{ type: "replaceInBlock", blockId: "b1" }],
    });
    expect(result.ok).toBe(false);
    if (result.ok) {
      throw new Error("expected ok:false");
    }
    expect(result.error).toContain("find");
  });

  test("rejects find/replace/text/comment strings over the length cap", () => {
    const tooLong = "x".repeat(100_001);

    const findTooLong = parseSuggestChangesInput({
      operations: [
        { type: "replaceInBlock", blockId: "b1", find: tooLong, replace: "y" },
      ],
    });
    expect(findTooLong.ok).toBe(false);
    if (findTooLong.ok) {
      throw new Error("expected ok:false");
    }
    expect(findTooLong.error).toContain("100,000-character limit");

    const replaceTooLong = parseSuggestChangesInput({
      operations: [
        { type: "replaceInBlock", blockId: "b1", find: "x", replace: tooLong },
      ],
    });
    expect(replaceTooLong.ok).toBe(false);
    if (replaceTooLong.ok) {
      throw new Error("expected ok:false");
    }
    expect(replaceTooLong.error).toContain("100,000-character limit");

    const textTooLong = parseSuggestChangesInput({
      operations: [
        {
          type: "replaceBlock",
          precondition: { blockContentHash: READ_HASH },
          blockId: "b1",
          text: tooLong,
        },
      ],
    });
    expect(textTooLong.ok).toBe(false);
    if (textTooLong.ok) {
      throw new Error("expected ok:false");
    }
    expect(textTooLong.error).toContain("100,000-character limit");

    const commentTooLong = parseSuggestChangesInput({
      operations: [
        {
          type: "deleteBlock",
          precondition: { blockContentHash: READ_HASH },
          blockId: "b1",
          comment: tooLong,
        },
      ],
    });
    expect(commentTooLong.ok).toBe(false);
    if (commentTooLong.ok) {
      throw new Error("expected ok:false");
    }
    expect(commentTooLong.error).toContain("100,000-character limit");
  });

  test("accepts every operation type the suggest_changes tool schema advertises", () => {
    // Guards the tool-schema derivation in tools.ts: since the schema's type
    // enum is computed from the contract's operation-type list minus an
    // exclusion list, a new contract type would silently appear in the enum
    // even though this parser rejects it. A superset fixture works for every
    // type because parseSuggestChangesInput ignores fields a type does not use.
    const supersetOperation = (type: string) => ({
      type,
      blockId: "b1",
      endBlockId: "b2",
      find: "old",
      replace: "new",
      text: "inserted",
      comment: "why",
      offset: 3,
      separator: " ",
      moveId: "move-1",
      numbering: { kind: "levelOnly", ilvl: 1 },
      properties: { numbering: { kind: "levelOnly", ilvl: 1 } },
      rows: [["a"]],
      range: {
        type: "textRange",
        story: "main",
        blockId: "b1",
        startOffset: 0,
        endOffset: 4,
        selectedTextHash: "h123",
      },
      formatting: { bold: true },
      marker: "[^1]",
      precondition: { blockContentHash: READ_HASH },
    });
    for (const type of SUGGEST_CHANGES_OPERATION_TYPES) {
      const result = parseSuggestChangesInput({
        operations: [supersetOperation(type)],
      });
      expect(result.ok, type).toBe(true);
    }
    for (const excludedType of ["commentOnBlock", "insertSignatureTable"]) {
      const result = parseSuggestChangesInput({
        operations: [supersetOperation(excludedType)],
      });
      expect(result.ok, excludedType).toBe(false);
    }
  });

  test("accepts a row-count target for vertical cell merging", () => {
    expect(
      parseSuggestChangesInput({
        operations: [
          {
            type: "mergeTableCells",
            blockId: "b1",
            rowCount: 3,
          },
        ],
      }),
    ).toEqual({
      ok: true,
      read: "blocks",
      normalizations: [],
      operations: [
        {
          id: MINTED_FIRST_ID,
          type: "mergeTableCells",
          blockId: "b1",
          rowCount: 3,
        },
      ],
    });
  });
});

describe("prepareFolioAgentDocumentOperationBatch", () => {
  test("delegates to the canonical core parser and produces an equivalent batch", () => {
    const operations = [
      {
        id: "op-1",
        type: "replaceInBlock",
        blockId: "p1",
        find: "Heading",
        replace: "Intro",
      },
    ] as const;

    expect(
      prepareFolioAgentDocumentOperationBatch({
        read: "blocks",
        operations,
        mode: "tracked-changes",
        dryRun: true,
      }),
    ).toEqual({
      read: "blocks",
      batch: parseBlockGuardedFolioDocumentOperationBatch({
        version: 1,
        operations,
        mode: "tracked-changes",
        dryRun: true,
      }),
    });
  });

  test("rejects malformed cast input through the canonical core parser", () => {
    expect(() =>
      prepareFolioAgentDocumentOperationBatch({
        read: "blocks",
        operations: [
          {
            id: "op-1",
            type: "replaceRange",
            replace: "Intro",
          } as unknown as FolioGuardedDocumentOperation,
        ],
      }),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
  });
});
