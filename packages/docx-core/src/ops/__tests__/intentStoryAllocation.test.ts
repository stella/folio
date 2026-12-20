/**
 * Allocating an editor intent's identities reads every story it addresses:
 * a story the package lacks is a caller's input, refused as one, and a list
 * spanning stories counts the paragraphs of each.
 */
import { expect, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import { paragraphNumberingReference } from "../../model/paragraphNumbering";
import { applyDocumentOps } from "../apply";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type EditorIntent,
} from "../editorIntent";
import { DOCUMENT_OP_REFUSAL_REASONS } from "../refusal";
import { OP_STORIES } from "../types";

const HEADER = { kind: "header", rId: "rIdHeader" } as const;
const MISSING = { kind: "header", rId: "rIdMissing" } as const;

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const MAIN_IDS = ["00000001", "00000002"] as const;
const HEADER_IDS = ["0000000A", "0000000B", "0000000C", "0000000D"] as const;

const document: Document = {
  package: {
    document: {
      content: MAIN_IDS.map((id) => paragraph(id, "Main words.")),
    },
    headers: new Map([
      [
        HEADER.rId,
        {
          type: "header",
          hdrFtrType: "default",
          content: HEADER_IDS.map((id) => paragraph(id, "Header words.")),
        },
      ],
    ]),
  },
};

const DATE = "2026-12-20T00:00:00Z";

test("allocating a replacement in a story the package lacks refuses it", () => {
  const intent: EditorIntent = {
    type: "replaceText",
    from: { story: MISSING, blockId: "0000000A", offset: 0 },
    to: { story: MISSING, blockId: "0000000A", offset: 2 },
    text: "x",
  };
  const allocated = allocateEditorIntentIds(document, intent);
  expect(allocated.isErr() && allocated.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
  );
});

test("allocating a list with an item in a story the package lacks refuses it", () => {
  const intent: EditorIntent = {
    type: "setList",
    items: [
      {
        at: { story: OP_STORIES.MAIN, blockId: MAIN_IDS[0], offset: 0 },
        ilvl: 0,
      },
      { at: { story: MISSING, blockId: "0000000A", offset: 0 }, ilvl: 0 },
    ],
    target: { type: "existing", numId: 1 },
  };
  const allocated = allocateEditorIntentIds(document, intent);
  expect(allocated.isErr() && allocated.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
  );
});

test("a suggested list spanning stories draws enough identities for each item", () => {
  const intent: EditorIntent = {
    type: "setList",
    items: [
      {
        at: { story: OP_STORIES.MAIN, blockId: MAIN_IDS[0], offset: 0 },
        ilvl: 0,
      },
      ...HEADER_IDS.map((blockId) => ({
        at: { story: HEADER, blockId, offset: 0 },
        ilvl: 0,
      })),
    ],
    target: { type: "existing", numId: 1 },
  };
  const ids = allocateEditorIntentIds(document, intent).unwrap();
  const compiled = compileEditorIntent(document, {
    intent,
    mode: {
      type: "suggesting",
      revision: { id: ids.revisionId, author: "A", date: DATE },
      newIds: ids.newIds,
    },
  }).unwrap();
  const applied = applyDocumentOps(document, compiled.ops).unwrap();
  const header = applied.document.package.headers?.get(HEADER.rId);
  expect(
    header?.content.map((block) =>
      block.type === "paragraph" ? block.formatting?.numPr : undefined,
    ),
  ).toEqual(
    HEADER_IDS.map(() => paragraphNumberingReference({ numId: 1, ilvl: 0 })),
  );
});
