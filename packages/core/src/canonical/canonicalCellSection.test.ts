/**
 * A document that arrived with a section break inside a table cell: an
 * operation has the same answer on it as made, cloned and reopened, and the
 * editor refuses to undo the edit that removed the break.
 */

import { panic } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import {
  applyBatch,
  applyClientBatches,
  applyDocumentOp,
  createClient,
  createSequencer,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "@stll/docx-core/ops";

import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import type { Document, Paragraph, Table } from "../types/document";
import { readModel } from "../types/documentModel";
import { createEmptyDocument } from "../utils/createDocument";
import {
  type CanonicalCommittedBatch,
  type CanonicalSelection,
  createCanonicalSession,
  publishCanonicalProjection,
} from "./canonicalSession";

const story = OP_STORIES.MAIN;

const paragraph = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const arrived = (): Document => {
  const document = createEmptyDocument();
  document.package.document.content = [
    paragraph("74000001", "Before"),
    {
      type: "table",
      columnWidths: [4800],
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  ...paragraph("74000002", "Inner"),
                  sectionProperties: { pageWidth: 11_906, pageHeight: 16_838 },
                },
                paragraph("74000003", "Beside"),
              ],
            },
          ],
        },
      ],
    },
    paragraph("74000004", "After"),
  ];
  document.package.document.sections = undefined;
  return document;
};

/** The document as a package of its own reads back. */
const reopened = async (document: Document): Promise<Document> => {
  const copy = structuredClone(document);
  delete copy.originalBuffer;
  return parseDocx(await createDocx(copy), {
    preloadFonts: false,
    detectVariables: false,
  });
};

const inCell = (document: Document, at: number): Paragraph => {
  const table = document.package.document.content.find(
    (block): block is Table => block.type === "table",
  );
  const block = table?.rows.at(0)?.cells.at(0)?.content.at(at);
  return block?.type === "paragraph" ? block : panic("The cell's paragraph.");
};

/** A paragraph with a section, and one without. */
const toggled = (document: Document, at: number): DocumentOp => {
  const from = inCell(document, at);
  const { sectionProperties, ...without } = from;
  return {
    type: "replaceBlocks",
    story,
    expected: [from],
    blocks: [
      sectionProperties === undefined
        ? { ...from, sectionProperties: { pageWidth: 11_906 } }
        : without,
    ],
    sectionBoundaries: "replace",
  };
};

const answer = (document: Document, op: DocumentOp): string => {
  const result = applyDocumentOp(document, op);
  return result.isOk() ? "applied" : result.error.reason;
};

test("an operation has the same answer on a document as made, cloned and reopened", async () => {
  const made = arrived();
  for (const document of [made, structuredClone(made), await reopened(made)]) {
    expect(answer(document, toggled(document, 0))).toBe("applied");
    expect(answer(document, toggled(document, 1))).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY,
    );
    const removed = applyDocumentOp(document, toggled(document, 0)).unwrap();
    for (const without of [
      removed.document,
      structuredClone(removed.document),
      await reopened(removed.document),
    ])
      expect(answer(without, toggled(without, 0))).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY,
      );
  }
});

test("the editor refuses to undo the edit that removed it, and stays as it is", async () => {
  const session = createCanonicalSession(await reopened(arrived())).unwrap();
  const state = EditorState.create({ schema, doc: session.projection.doc });
  const joined = publishCanonicalProjection({
    session,
    state,
    commit: session
      .prepareIntent(state, {
        type: "joinParagraphs",
        story,
        blockId: "74000002",
        nextBlockId: "74000003",
      })
      .unwrap(),
  }).unwrap().state;
  const after = readModel(session.document);
  expect(inCell(after, 0).sectionProperties).toBeUndefined();
  const undo = session.prepareUndo(joined);
  expect(undo.isErr() ? undo.error.message : "undone").toContain(
    "A section cannot end inside a table cell.",
  );
  expect(session.document).toBe(after);
});

test("a rejected removal the client takes back by inspection reaches the session", () => {
  const session = createCanonicalSession(arrived()).unwrap();
  const client = createClient(readModel(session.document));
  const caret: CanonicalSelection = {
    type: "text",
    anchor: { story, blockId: "74000004", offset: 0 },
    head: { story, blockId: "74000004", offset: 0 },
  };
  let state = EditorState.create({ schema, doc: session.projection.doc });
  // The member takes the section out of the cell, then deletes the cell's
  // other paragraph; both stay pending.
  for (const [opId, op] of [
    ["removal", toggled(readModel(session.document), 0)],
    [
      "deletion",
      { type: DOCUMENT_OP_TYPES.DELETE_BLOCKS, story, blockIds: ["74000003"] },
    ],
  ] satisfies [string, DocumentOp][]) {
    const commit = session.prepareOps(state, [op], caret).unwrap();
    state = publishCanonicalProjection({ session, state, commit }).unwrap()
      .state;
    client
      .enqueue({
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId,
        actor: "local",
        baseRev: 0,
        ops: commit.batches.flat(),
      })
      .unwrap();
  }
  const pending = readModel(session.document);
  const submitted = client.nextSubmission();
  if (submitted === undefined) return panic("The removal is submitted.");
  const rejection = createSequencer(arrived()).submit({
    ...submitted,
    baseRev: 5,
  });
  if (rejection.type !== "reject")
    return panic("A batch from no revision is rejected.");
  // The client takes the deletion back, then the removal, which restores
  // the section in the cell, and deletes again.
  const [change, ...others] = client.receiveReject(rejection);
  expect(others).toEqual([]);
  if (change?.type !== "rebased") return panic("The change is rebased.");
  const [undoDeletion, undoRemoval] = change.batches;
  if (undoDeletion === undefined || undoRemoval === undefined)
    return panic("The change takes both edits back.");
  const restored = applyBatch(pending, undoDeletion.ops).unwrap();
  const refused = applyBatch(restored.document, undoRemoval.ops);
  expect(refused.isErr() ? refused.error.reason : "applied").toBe(
    DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY,
  );

  const committed: CanonicalCommittedBatch[] = [];
  session.onCommitted((batch) => committed.push(batch));
  const remote = session.prepareRemote(state, change);
  if (remote.isErr()) return panic(remote.error.message);
  publishCanonicalProjection({ session, state, commit: remote.value }).unwrap();
  expect(readModel(session.document)).toEqual(client.document);
  // A save mirror replays the committed feed by each batch's kind and
  // reaches the session's document.
  const [feed, ...later] = committed;
  expect(later).toEqual([]);
  if (feed === undefined) return panic("The remote edit is committed.");
  const mirrored = applyClientBatches(pending, feed.batches).unwrap();
  expect(readModel(mirrored.document)).toEqual(readModel(session.document));
});
