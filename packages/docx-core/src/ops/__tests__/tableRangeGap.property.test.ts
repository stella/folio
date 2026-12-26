import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, Paragraph, Table } from "../../model/document";
import { applyDocumentOps } from "../apply";
import { DOCUMENT_OP_TYPES, OP_STORIES } from "../types";

const makeDocument = (
  content: Document["package"]["document"]["content"],
): Document => ({
  package: { document: { content } },
});

const makeParagraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

test(
  "deleting a table keeps range boundaries before a following block-level end and inverts cleanly",
  async () => {
    await assertProperty(
      fc.property(
        fc.integer({ min: 1, max: 999 }),
        fc.string({ minLength: 1, maxLength: 12 }),
        (bookmarkId, cellText) => {
          const start = {
            type: "bookmarkStart",
            id: bookmarkId,
            name: `B_${bookmarkId}`,
          } as const;
          const end = { type: "bookmarkEnd", id: bookmarkId } as const;
          const tableWithStart: Table = {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [
                  {
                    type: "tableCell",
                    content: [
                      {
                        type: "paragraph",
                        paraId: "00000010",
                        content: [
                          start,
                          {
                            type: "run",
                            content: [{ type: "text", text: cellText }],
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
          };
          const trailing = makeParagraph("00000020", "after");
          const document = makeDocument([tableWithStart, end, trailing]);
          const deleted = applyDocumentOps(document, [
            {
              type: DOCUMENT_OP_TYPES.DELETE_TABLE,
              story: OP_STORIES.MAIN,
              blockId: "00000010",
              expected: tableWithStart,
            },
          ]);
          expect(deleted.isOk()).toBe(true);
          if (deleted.isErr()) return;
          expect(deleted.value.document.package.document.content).toEqual([
            start,
            end,
            trailing,
          ]);
          const undone = applyDocumentOps(
            deleted.value.document,
            deleted.value.inverse,
          );
          expect(undone.isOk()).toBe(true);
          if (undone.isErr()) return;
          expect(undone.value.document.package.document.content).toEqual(
            document.package.document.content,
          );
        },
      ),
      {
        id: "deleting a table keeps range boundaries before a following block-level end and inverts cleanly",
      },
    );
  },
  propertyTestTimeout(5_000),
);
