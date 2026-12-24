import { expect, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { applyDocumentOps } from "../apply";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../types";

const hex = (value: number): string =>
  value.toString(16).toUpperCase().padStart(8, "0");
const HOST = 0x1000;
const BOXED = 0x100000;

/** Paragraphs each drawing one text box, counting the boxes and ids read. */
const boxedDocument = (boxes: number, reads: { count: number }): Document => {
  const paragraph = (id: number, content: Paragraph["content"]): Paragraph => ({
    type: "paragraph",
    get paraId() {
      reads.count += 1;
      return hex(id);
    },
    content,
  });
  return {
    package: {
      document: {
        content: Array.from({ length: boxes }, (_, index) => {
          const content = [
            paragraph(BOXED + index, [
              { type: "run", content: [{ type: "text", text: "Boxed" }] },
            ]),
          ];
          return paragraph(HOST + index, [
            {
              type: "run",
              content: [
                {
                  type: "shape",
                  shape: {
                    type: "shape",
                    shapeType: "textBox",
                    size: { width: 1, height: 1 },
                    textBody: {
                      get content() {
                        reads.count += 1;
                        return content;
                      },
                    },
                  },
                },
              ],
            },
          ]);
        }),
      },
    },
  };
};

const typing = (index: number): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.INSERT_TEXT,
  at: { story: OP_STORIES.MAIN, blockId: hex(BOXED + index), offset: 1 },
  text: "x",
  runProps: INHERIT_RUN_PROPS,
});

/** What an operation in each of `edits` boxes reads once the document is known. */
const readsPerBatch = (boxes: number, edits: number): number => {
  const reads = { count: 0 };
  const document = boxedDocument(boxes, reads);
  const known = applyDocumentOps(document, [typing(0)]).unwrap().document;
  reads.count = 0;
  applyDocumentOps(
    known,
    Array.from({ length: edits }, (_, index) => typing(index + 1)),
  ).unwrap();
  return reads.count;
};

test("an operation in a text box reads no more when the story draws more boxes", () => {
  const few = readsPerBatch(40, 20);
  expect(few).toBeGreaterThan(0);
  expect(readsPerBatch(160, 20)).toBe(few);
  expect(readsPerBatch(640, 20)).toBe(few);
});
