/**
 * A tracked paragraph deletion asks whether the ids it creates are held
 * elsewhere through the package's key index, per key, so its cost follows
 * what it touches, not the document's size: no deletion takes a census of
 * every identity in the package.
 */
import { expect, spyOn, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { validateOpsDocument } from "../contract";
import * as identities from "../ids";
import { type DeleteBlocksOp, DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const DELETIONS = 4;

const deletion = (blockId: string, index: number): DeleteBlocksOp => ({
  type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
  story: OP_STORIES.MAIN,
  blockIds: [blockId],
  revision: {
    id: 1000 + index * 10,
    author: "Reviewer",
    date: "2026-12-07T00:00:00Z",
  },
  newIds: {
    revision: Array.from({ length: 8 }, (_, at) => 1001 + index * 10 + at),
  },
});

test.each([16, 64])(
  "tracked paragraph deletions list no package identities at width %i",
  (width) => {
    const id = (index: number) => identities.formatParaId(index + 1);
    let document: Document = {
      package: {
        document: {
          content: Array.from({ length: width }, (_, index) =>
            paragraph(id(index), `Text ${String(index)}`),
          ),
        },
      },
    };
    // Opening the document checks its contract once, a census included.
    if (validateOpsDocument(document).isErr()) throw new Error("invalid seed");
    const packageKeys = identities.packageIdentityKeys;
    let enumerated = 0;
    const census = spyOn(identities, "packageIdentityKeys").mockImplementation(
      (pkg) => {
        const listed = packageKeys(pkg);
        enumerated += listed.length;
        return listed;
      },
    );
    try {
      for (let index = 0; index < DELETIONS; index += 1) {
        const result = applyDocumentOps(document, [
          deletion(id(index * 2), index),
        ]);
        if (result.isErr()) throw result.error;
        document = result.value.document;
      }
      expect(
        document.package.document.content.filter(
          (block) => block.type === "paragraph" && block.pPrMark !== undefined,
        ),
      ).toHaveLength(DELETIONS);
      expect({ calls: census.mock.calls.length, enumerated }).toEqual({
        calls: 0,
        enumerated: 0,
      });
    } finally {
      census.mockRestore();
    }
  },
);
