import { Result } from "better-result";
import { expect, spyOn, test } from "bun:test";

import { MAX_REVISION_ID, type Paragraph } from "@stll/docx-core/model";
import * as documentOperations from "@stll/docx-core/ops";

import { FolioDocxReviewer } from "../ai-edits/headless";
import type {
  FolioDocumentOperation,
  FolioDocumentOperationMode,
} from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { createEmptyDocument } from "../utils/createDocument";

const paragraph = (id: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId: id,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const fixture = async () => {
  const template = createEmptyDocument();
  const content = Array.from({ length: 10 }, (_, index) =>
    paragraph(
      (index + 1).toString(16).padStart(8, "0"),
      index === 0 ? "Anchor" : `Original ${index + 1}`,
    ),
  );
  const input = await createDocx({
    ...template,
    package: {
      ...template.package,
      document: { content },
    },
  });
  return (await prepareCanonicalDocxInput(input)).unwrap().slice().buffer;
};

const open = async (input: ArrayBuffer) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(input.slice(0), {
    session: "canonical",
  });
  const anchor = reviewer
    .snapshot()
    .blocks.find(({ text }) => text === "Anchor");
  const retired = reviewer
    .snapshot()
    .blocks.find(({ text }) => text === "Original 3");
  if (anchor === undefined || retired === undefined)
    throw new Error("Expected fixture identities");
  const deleted = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode: "direct",
      atomic: true,
      operations: [{ type: "deleteBlock", id: "retire", blockId: retired.id }],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(deleted.skipped).toEqual([]);
  expect(deleted.applied).toHaveLength(1);
  return { reviewer, anchor };
};

const appendRun = ({
  reviewer,
  anchor,
  count,
  edge,
  mode,
  idSeed,
}: {
  reviewer: FolioDocxReviewer;
  anchor: string;
  count: number;
  edge: "insertBeforeBlock" | "insertAfterBlock";
  mode: FolioDocumentOperationMode;
  idSeed?: number;
}) => {
  const operations = Array.from(
    { length: count },
    (_, index) =>
      ({
        type: edge,
        id: `insert-${index}`,
        blockId: anchor,
        text: `Inserted ${index}`,
      }) satisfies FolioDocumentOperation,
  );
  return reviewer.applyDocumentOperations(
    { version: 1, mode, atomic: idSeed === undefined, operations },
    {
      undefinedReferences: "refuse",
      revisionStamp: { idSeed: idSeed ?? 101, date: "2026-03-01T00:00:00Z" },
    },
  );
};

/** The same insertions as separate calls, each from where the last one ended. */
const oneAtATime = (request: Parameters<typeof appendRun>[0]) => {
  let idSeed = request.idSeed ?? 101;
  return Array.from({ length: request.count }, (_, index) => {
    const result = request.reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: request.mode,
        operations: [
          {
            type: request.edge,
            id: `insert-${index}`,
            blockId:
              request.edge === "insertAfterBlock" && index > 0
                ? lastInserted(request.reviewer)
                : request.anchor,
            text: `Inserted ${index}`,
          },
        ],
      },
      {
        undefinedReferences: "refuse",
        revisionStamp: { idSeed, date: "2026-03-01T00:00:00Z" },
      },
    );
    idSeed = result.nextRevisionId ?? idSeed;
    return result;
  });
};

const lastInserted = (reviewer: FolioDocxReviewer): string => {
  const block = reviewer
    .snapshot()
    .blocks.findLast(({ text }) => text.startsWith("Inserted "));
  if (block === undefined) throw new Error("Expected an inserted paragraph");
  return block.id;
};

const texts = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map(({ text }) => text);

test.each([
  ["insertBeforeBlock", "tracked-changes", 12],
  ["insertAfterBlock", "direct", 24],
  ["insertAfterBlock", "tracked-changes", 48],
] as const)(
  "%s (%s) gives each of %i paragraphs an id of its own, as separate calls do",
  async (edge, mode, count) => {
    const input = await fixture();
    const batch = await open(input);
    const separate = await open(input);
    const actual = appendRun({
      reviewer: batch.reviewer,
      anchor: batch.anchor.id,
      count,
      edge,
      mode,
    });
    expect(actual.skipped).toEqual([]);
    expect(actual.applied).toHaveLength(count);
    const ids = batch.reviewer.snapshot().blocks.map(({ id }) => id);
    expect(new Set(ids).size).toBe(ids.length);
    oneAtATime({
      reviewer: separate.reviewer,
      anchor: separate.anchor.id,
      count,
      edge,
      mode,
    });
    expect(batch.reviewer.snapshot()).toStrictEqual(
      separate.reviewer.snapshot(),
    );
  },
);

test("revision exhaustion keeps the operations that still had an id", async () => {
  const input = await fixture();
  const batch = await open(input);
  const separate = await open(input);
  const request = {
    count: 4,
    edge: "insertBeforeBlock",
    mode: "tracked-changes",
    idSeed: MAX_REVISION_ID - 3,
  } as const;
  const actual = appendRun({
    ...request,
    reviewer: batch.reviewer,
    anchor: batch.anchor.id,
  });
  expect(actual.applied).toHaveLength(2);
  expect(actual.skipped).toHaveLength(2);
  const calls = oneAtATime({
    ...request,
    reviewer: separate.reviewer,
    anchor: separate.anchor.id,
  });
  expect(actual.skipped).toEqual(calls.flatMap(({ skipped }) => skipped));
  expect(texts(batch.reviewer)).toEqual(texts(separate.reviewer));
});

test("a refused draft leaves its paragraph id available for the next operation", async () => {
  const { reviewer, anchor } = await open(await fixture());
  const ordinaryCompile = documentOperations.compileEditorIntent;
  const selected = new Map<string, string | undefined>();
  const compile = spyOn(
    documentOperations,
    "compileEditorIntent",
  ).mockImplementation((document, options) => {
    const compiled = ordinaryCompile(document, options);
    if (options.intent.type !== "insertParagraphs" || compiled.isErr())
      return compiled;
    const leaf = options.intent.paragraphs.at(0)?.content.at(0);
    const text = leaf?.type === "run" ? leaf.content.at(0) : undefined;
    const original = compiled.value.ops.at(0);
    if (
      text?.type !== "text" ||
      original?.type !== documentOperations.DOCUMENT_OP_TYPES.INSERT_BLOCKS
    )
      return compiled;
    const block = original.blocks.at(0);
    selected.set(text.text, block?.paraId);
    if (text.text !== "Inserted 2" || block === undefined) return compiled;
    // A real paragraph collision, after compilation has selected the id.
    return Result.ok({
      ...compiled.value,
      ops: [{ ...original, blocks: [{ ...block, paraId: anchor.id }] }],
    });
  });
  try {
    const { applied, skipped } = appendRun({
      reviewer,
      anchor: anchor.id,
      count: 4,
      edge: "insertBeforeBlock",
      mode: "tracked-changes",
      idSeed: 101,
    });
    expect(applied).toHaveLength(3);
    expect(skipped).toHaveLength(1);
    expect(skipped.at(0)?.message).toContain("paragraph id is already used");
    const refusedId = selected.get("Inserted 2");
    expect(refusedId).toBeDefined();
    expect(selected.get("Inserted 3")).toBe(refusedId);
  } finally {
    compile.mockRestore();
  }
});

test("a batch past the last paragraph id refuses what has none left", async () => {
  const { reviewer, anchor } = await open(await fixture());
  const fresh = documentOperations.freshLeasedIds;
  const last = documentOperations.ID_KIND_LIMITS.paragraph - 1;
  const index = spyOn(documentOperations, "freshLeasedIds").mockImplementation(
    (options) =>
      fresh(
        options.kind === documentOperations.ID_LEASE_KINDS.PARAGRAPH &&
          options.lease === undefined
          ? // Represent an occupied legal prefix without billions of blocks.
            // The real allocator still probes the final slot and reports exhaustion.
            { ...options, from: last }
          : options,
      ),
  );
  try {
    const { applied, skipped } = appendRun({
      reviewer,
      anchor: anchor.id,
      count: 3,
      edge: "insertBeforeBlock",
      mode: "tracked-changes",
      idSeed: 101,
    });
    expect(applied).toHaveLength(1);
    expect(skipped.map(({ message }) => message)).toEqual([
      "The paragraph identity space is exhausted.",
      "The paragraph identity space is exhausted.",
    ]);
  } finally {
    index.mockRestore();
  }
});
