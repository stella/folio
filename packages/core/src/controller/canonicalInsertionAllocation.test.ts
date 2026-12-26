import { expect, spyOn, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { type IdLease, normalizeForOps } from "@stll/docx-core/ops";
import * as documentOperations from "@stll/docx-core/ops";

import { createFolioAIEditSnapshot } from "../ai-edits/snapshot";
import { CanonicalPublicOperations } from "../canonical/canonicalPublicOperations";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "../canonical/canonicalSession";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationMode,
} from "../document-operations";
import { readModel } from "../types/documentModel";

const source = normalizeForOps({
  package: {
    document: {
      content: [
        {
          type: "paragraph",
          paraId: "10000001",
          content: [{ type: "run", content: [{ type: "text", text: "Left" }] }],
        },
        {
          type: "paragraph",
          paraId: "10000002",
          content: [
            { type: "run", content: [{ type: "text", text: "Right" }] },
          ],
        },
      ],
    },
  },
});

const setup = (
  lease?: IdLease,
  mode: FolioDocumentOperationMode = "direct",
) => {
  const session = createCanonicalSession(
    source,
    undefined,
    lease === undefined ? {} : { idLease: lease },
  ).unwrap();
  let state = EditorState.create({ doc: session.projection.doc });
  const executor = new CanonicalPublicOperations({
    snapshotState: ({ doc }) => createFolioAIEditSnapshot(doc),
    undoLimit: Number.POSITIVE_INFINITY,
    session,
    getState: () => state,
    publish: (commit) => {
      const published = publishCanonicalProjection({ state, session, commit });
      if (published.isErr()) return false;
      state = published.value.state;
      return true;
    },
  });
  const apply = (operations: readonly FolioDocumentOperation[]) =>
    executor.apply({
      snapshot: createFolioAIEditSnapshot(state.doc),
      batch: { version: 1, mode, operations },
      undefinedReferences: "refuse",
      revisionStamp: { idSeed: 1, date: "2026-01-02T03:04:05Z" },
    });
  return { session, apply, state: () => state };
};

test("scarce ids go to the operations in listed order, and one left without any publishes nothing", () => {
  const lease = {
    blocks: [{ kind: "paragraph", start: 0x20000001, end: 0x20000003 }],
  } as const satisfies IdLease;
  const editor = setup(lease);
  const original = structuredClone(source);
  const result = editor.apply([
    { id: "two", type: "insertAfterBlock", blockId: "10000001", text: "Y\nZ" },
    { id: "one", type: "insertBeforeBlock", blockId: "10000002", text: "X" },
  ]);
  expect(result.applied.map(({ id }) => id)).toEqual(["two"]);
  expect(result.skipped.map(({ id }) => id)).toEqual(["one"]);
  expect(editor.session.version).toBe(1);
  expect([...editor.session.reservedBlockIds].toSorted()).toEqual([
    "10000001",
    "10000002",
    "20000001",
    "20000002",
  ]);
  expect(source).toStrictEqual(original);
  expect(lease.blocks).toEqual([
    { kind: "paragraph", start: 0x20000001, end: 0x20000003 },
  ]);
});

test.each([
  ["direct", 4],
  ["direct", 8],
  ["tracked-changes", 4],
  ["tracked-changes", 8],
] as const)(
  "leased admission avoids a package census per reordered insertion (%s, %i)",
  (mode, count) => {
    const first = 0x20000001;
    const lease = {
      blocks: [
        { kind: "paragraph", start: first, end: first + count },
        { kind: "revision", start: 1, end: 1 + 4 * count },
      ],
    } satisfies IdLease;
    const editor = setup(lease, mode);
    const operations = Array.from(
      { length: count },
      (_, index) =>
        ({
          id: `insert-${index}`,
          type: "insertBeforeBlock",
          blockId: "10000002",
          text: `Added ${index}`,
        }) satisfies FolioDocumentOperation,
    );
    const census = spyOn(documentOperations, "leasedIdCensus");
    try {
      const result = editor.apply(operations);
      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual(
        operations.map(({ id }) => id),
      );
      expect(census).toHaveBeenCalledTimes(1);
      if (mode === "tracked-changes")
        expect(
          result.applied.every(({ revisionId }) => revisionId !== undefined),
        ).toBe(true);
      expect(editor.session.reservedBlockIds).toEqual(
        new Set([
          "10000001",
          "10000002",
          ...Array.from({ length: count }, (_, offset) =>
            documentOperations.formatParaId(first + offset),
          ),
        ]),
      );
    } finally {
      census.mockRestore();
    }
  },
);

test("paragraph and attached comment ids go to the insertions in listed order", () => {
  const beforeRight = {
    id: "second",
    type: "insertBeforeBlock",
    blockId: "10000002",
    text: "Second",
    comment: { text: "Second comment" },
  } as const satisfies FolioDocumentOperation;
  const afterLeft = {
    id: "first",
    type: "insertAfterBlock",
    blockId: "10000001",
    text: "First",
    comment: { text: "First comment" },
  } as const satisfies FolioDocumentOperation;
  const paragraphs = (editor: ReturnType<typeof setup>) =>
    readModel(editor.session.document)
      .package.document.content.filter((block) => block.type === "paragraph")
      .map(({ paraId, content }) => ({ paraId, content }));
  for (const operations of [
    [afterLeft, beforeRight],
    [beforeRight, afterLeft],
  ]) {
    const separate = setup();
    const answers = operations.map((operation) => separate.apply([operation]));
    for (const { skipped } of answers) expect(skipped).toEqual([]);
    const batch = setup();
    const result = batch.apply(operations);
    expect(result.skipped).toEqual([]);
    expect(result.applied).toEqual(answers.flatMap(({ applied }) => applied));
    expect(paragraphs(batch)).toStrictEqual(paragraphs(separate));
    expect(
      readModel(batch.session.document).package.document.comments,
    ).toStrictEqual(
      readModel(separate.session.document).package.document.comments,
    );
    expect(batch.session.version).toBe(1);
  }
});

test("a comment on inserted lines needs no original-story enumeration", () => {
  const editor = setup();
  const originalWidth = source.package.document.content.length;
  const walk = spyOn(documentOperations, "paragraphsThroughTextBoxes");
  try {
    const result = editor.apply([
      {
        id: "insert",
        type: "insertAfterBlock",
        blockId: "10000001",
        text: "First line\nLast line",
        comment: { text: "Both lines" },
      },
    ]);
    expect(result.skipped).toEqual([]);
    expect(result.applied.map(({ id }) => id)).toEqual(["insert"]);
    expect(
      walk.mock.calls.filter(
        ([document]) =>
          document.package.document.content.length === originalWidth,
      ),
    ).toHaveLength(0);
  } finally {
    walk.mockRestore();
  }
});
