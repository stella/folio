/**
 * An operation whose block an earlier operation of the same batch removed is
 * refused with a reason (`removedContent`), not applied to whatever took
 * the block's place and not thrown out of the batch.
 */

import { describe, expect, test } from "bun:test";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { paragraph } from "../docx/server/build";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";
import {
  getFolioDocumentOperationRemovedBlockIds,
  getTrackedFolioDocumentOperationRemovedBlockIds,
} from "./removed-blocks";

const buildReviewer = async (): Promise<FolioDocxReviewer> => {
  const document = createEmptyDocument();
  document.package.document.content = [
    paragraph("First clause."),
    paragraph("Second clause."),
    paragraph("Third clause."),
  ];
  const { docx } = await ensureParaIds(
    new Uint8Array(await createDocx(document)),
  );
  return FolioDocxReviewer.fromBuffer(
    docx.buffer.slice(
      docx.byteOffset,
      docx.byteOffset + docx.byteLength,
    ) as ArrayBuffer,
  );
};

describe("a batch that removes a block and then formats it", () => {
  // The format addresses the paragraph the deletion takes out, so it runs
  // first, as one at a time, and goes with the paragraph.
  test("formats the block before removing it and leaves the next paragraph alone", async () => {
    const reviewer = await buildReviewer();
    const second = reviewer
      .getContent()
      .find(({ text }) => text === "Second clause.");
    if (!second) {
      throw new Error("the fixture paragraph is missing");
    }
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          { id: "delete", type: "deleteBlock", blockId: second.id },
          {
            id: "center",
            type: "setBlockParagraphProperties",
            blockId: second.id,
            properties: { alignment: "center" },
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );

    // Under listed-order execution (batch rule "Paragraph identity"), `delete` removes
    // the paragraph first, so `center` is skipped with `missingBlock` and
    // leaves the next paragraph untouched.
    expect(result.applied.map(({ id }) => id)).toEqual(["delete"]);
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "center", reason: "missingBlock" },
    ]);
    expect(reviewer.getContent().map(({ text }) => text)).toEqual([
      "First clause.",
      "Third clause.",
    ]);
    expect(
      reviewer.getContent().some((block) => {
        switch (block.kind) {
          case "paragraph":
          case "heading":
          case "listItem":
            return block.directAlignment !== undefined;
          case "diagnostic":
            return false;
          default: {
            const unreachable: never = block;
            return unreachable;
          }
        }
      }),
    ).toBe(false);
    await reviewer.toBuffer();
  });

  // The format addresses the paragraph the merge joins away, so it runs
  // first, as one at a time; the merge then keeps the first paragraph's
  // properties, as it does tracked.
  test("applies a format of the block a direct merge removes before the merge", async () => {
    const reviewer = await buildReviewer();
    const [first, second] = reviewer.getContent();
    if (!first || !second)
      throw new Error("the fixture paragraphs are missing");

    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "direct",
        operations: [
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: first.id,
            separator: " ",
          },
          {
            id: "format-removed",
            type: "setBlockParagraphProperties",
            blockId: second.id,
            properties: { alignment: "center" },
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );

    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "format-removed",
      "merge",
    ]);
    expect(result.skipped).toEqual([]);
    expect(reviewer.getContent().at(0)?.text).toBe(
      `${first.text} ${second.text}`,
    );
  });

  test("allows an edit of the neighbor preserved by a tracked merge", async () => {
    const reviewer = await buildReviewer();
    const [first, second] = reviewer.getContent();
    if (!first || !second)
      throw new Error("the fixture paragraphs are missing");

    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: first.id,
            separator: " ",
          },
          {
            id: "format-neighbor",
            type: "setBlockParagraphProperties",
            blockId: second.id,
            properties: { alignment: "center" },
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );

    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "format-neighbor",
      "merge",
    ]);
    expect(result.skipped).toEqual([]);
  });

  test("allows formatting the tracked carrier after deleting its content", async () => {
    const reviewer = await buildReviewer();
    const blocks = reviewer.getContent();
    const beforeCarrier = blocks.at(-2);
    const carrier = blocks.at(-1);
    if (!beforeCarrier || !carrier)
      throw new Error("the fixture carrier is missing");

    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          { id: "delete-content", type: "deleteBlock", blockId: carrier.id },
          {
            id: "merge-into-carrier",
            type: "mergeBlockWithNext",
            blockId: beforeCarrier.id,
          },
          {
            id: "format-carrier",
            type: "setBlockParagraphProperties",
            blockId: carrier.id,
            properties: { alignment: "center" },
          },
        ],
      },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
      },
    );

    // Under listed-order execution (batch rule "The rule"), `delete-content` on
    // the final carrier runs first, leaving `merge-into-carrier` with a
    // pending paragraph-mark deletion and `format-carrier` applying to the
    // carrier.
    expect(result.applied.map(({ id }) => id).toSorted()).toEqual([
      "delete-content",
      "format-carrier",
    ]);
    expect(result.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "merge-into-carrier", reason: "noopOperation" },
    ]);
  });
});

describe("getFolioDocumentOperationRemovedBlockIds", () => {
  const blocks = [{ id: "A" }, { id: "B" }, { id: "C" }];

  test("a merge removes the block after its anchor", () => {
    expect([
      ...getFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "mergeBlockWithNext",
        blockId: "A",
      } as never),
    ]).toEqual(["B"]);
  });

  test("a merge does not remove its anchor", () => {
    expect(
      getFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "mergeBlockWithNext",
        blockId: "A",
      } as never).has("A"),
    ).toBe(false);
  });

  test("a tracked merge keeps the following block addressable", () => {
    expect([
      ...getTrackedFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "mergeBlockWithNext",
        blockId: "B",
      } as never),
    ]).toEqual([]);
  });

  test("a merge with an unknown anchor removes nothing", () => {
    expect([
      ...getFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "mergeBlockWithNext",
        blockId: "missing",
      } as never),
    ]).toEqual([]);
  });

  test("deleting carrier content removes its identity until a merge preserves it", () => {
    expect([
      ...getTrackedFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "deleteBlock",
        blockId: "C",
      } as never),
    ]).toEqual(["C"]);
  });

  test("deleting a non-carrier removes its identity", () => {
    expect([
      ...getFolioDocumentOperationRemovedBlockIds(blocks, {
        type: "deleteBlock",
        blockId: "B",
      } as never),
    ]).toEqual(["B"]);
  });
});
