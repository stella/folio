/**
 * A tracked deletion of a story's last paragraph behind a table another
 * author's pending deletion takes whole retires the break of the paragraph
 * before that table, in a join that waits on the table's deletion. Accepted
 * with it, in either order, it leaves what deleting both directly leaves;
 * the table's deletion rejected, the break stays; saved and reopened between
 * the two decisions, it resolves the same.
 */
import { describe, expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../../../../test/consumer-scenarios/support/batch-equals-replay";
import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const IDS = ["0000000A", "0000000B", "0000000C", "0000000D"] as const;

const MARKDOWN =
  "Opening\n\nTaxes\n\n| Term | Value |\n| --- | --- |\n| Period | 12 months |\n\nSchedules";

const reviewerOf = (bytes: ArrayBuffer | Uint8Array, author: string) =>
  FolioDocxReviewer.fromBuffer(
    bytes instanceof Uint8Array ? bytes.slice().buffer : bytes.slice(0),
    {
      author,
      session: "canonical",
    },
  );

const apply = (
  reviewer: FolioDocxReviewer,
  operations: FolioDocumentOperation[],
  mode: "direct" | "tracked-changes",
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  ).skipped;

const original = async (): Promise<Uint8Array> => {
  const document = fromMarkdown(MARKDOWN);
  document.package.document.content.forEach((block, index) => {
    const id = IDS[index];
    if (block.type === "paragraph" && id !== undefined) block.paraId = id;
  });
  const prepared = await prepareCanonicalDocxInput(await createDocx(document));
  if (prepared.isErr()) throw prepared.error;
  return prepared.value;
};

const tableId = (reviewer: FolioDocxReviewer): string => {
  const cell = reviewer.getContent().find((block) => block.table !== undefined);
  if (cell === undefined) throw new Error("Expected the table");
  return cell.id;
};

const deleteTable = (reviewer: FolioDocxReviewer) => [
  { id: "table", type: "deleteTable", blockId: tableId(reviewer) } as const,
];
const DELETE_LAST: FolioDocumentOperation[] = [
  { id: "last", type: "deleteBlock", blockId: "0000000D" },
];
const DELETE_BEFORE_TABLE: FolioDocumentOperation = {
  id: "taxes",
  type: "deleteBlock",
  blockId: "0000000B",
};
/** The last paragraph, then the one before the table, in one batch. */
const DELETE_BOTH: FolioDocumentOperation[] = [
  ...DELETE_LAST,
  DELETE_BEFORE_TABLE,
];

/** Each paragraph's id, words and style. */
const paragraphs = (reviewer: FolioDocxReviewer): string[] =>
  reviewer
    .snapshot()
    .blocks.filter((block) => block.table === undefined)
    .map(
      (block) =>
        `${block.id} ${block.text} ${"styleId" in block ? (block.styleId ?? "-") : "-"}`,
    );

/** The deletions pending: the table's by Earlier, the paragraphs' by Editor. */
const pending = async (
  deletion: FolioDocumentOperation[],
): Promise<ArrayBuffer | Uint8Array> => {
  const earlier = await reviewerOf(await original(), "Earlier");
  expect(apply(earlier, deleteTable(earlier), "tracked-changes")).toEqual([]);
  const editor = await reviewerOf(await earlier.toBuffer(), "Editor");
  expect(apply(editor, deletion, "tracked-changes")).toEqual([]);
  return editor.toBuffer();
};

type Decision = "accept" | "reject";

/** The document once each author's changes are decided, in this order. */
const resolved = async (
  steps: readonly (readonly [author: string, decision: Decision])[],
  {
    reopen,
    deletion = DELETE_LAST,
  }: { reopen: boolean; deletion?: FolioDocumentOperation[] },
): Promise<string[]> => {
  let reviewer = await reviewerOf(await pending(deletion), "Reviewer");
  for (const [author, decision] of steps) {
    for (const change of reviewer.getChanges())
      if (change.author === author) {
        if (decision === "accept") reviewer.acceptChange(change);
        else reviewer.rejectChange(change);
      }
    expect(
      reviewer.getChanges().filter((change) => change.author === author),
    ).toEqual([]);
    // oxlint-disable-next-line no-await-in-loop -- each reopen reads the previous save
    if (reopen)
      reviewer = await reviewerOf(await reviewer.toBuffer(), "Reviewer");
  }
  expect(reviewer.getChanges()).toEqual([]);
  return paragraphs(reviewer);
};

/** The document the same decisions leave made directly. */
const direct = async (
  { table, last }: Record<"table" | "last", Decision>,
  deletion = DELETE_LAST,
): Promise<string[]> => {
  const reviewer = await reviewerOf(await original(), "Editor");
  if (table === "accept")
    expect(apply(reviewer, deleteTable(reviewer), "direct")).toEqual([]);
  if (last === "accept")
    expect(apply(reviewer, deletion, "direct")).toEqual([]);
  return paragraphs(reviewer);
};

const DECISIONS: readonly Record<"table" | "last", Decision>[] = [
  { table: "accept", last: "accept" },
  { table: "accept", last: "reject" },
  { table: "reject", last: "accept" },
  { table: "reject", last: "reject" },
];

describe("a tracked deletion of the last paragraph behind a table pending deletion", () => {
  test("joins the paragraph before the table once both deletions are accepted", async () => {
    expect(
      await resolved(
        [
          ["Earlier", "accept"],
          ["Editor", "accept"],
        ],
        { reopen: false },
      ),
    ).toEqual(["0000000A Opening -", "0000000D Taxes -"]);
  });

  for (const [shape, deletion] of [
    ["the last paragraph", DELETE_LAST],
    ["it and the paragraph before the table", DELETE_BOTH],
  ] as const)
    for (const { table, last } of DECISIONS)
      for (const reopen of [false, true])
        test(`deleting ${shape} resolves alike in either order (table ${table}ed, deletion ${last}ed${reopen ? ", reopened" : ""})`, async () => {
          const tableFirst = await resolved(
            [
              ["Earlier", table],
              ["Editor", last],
            ],
            { reopen, deletion },
          );
          const lastFirst = await resolved(
            [
              ["Editor", last],
              ["Earlier", table],
            ],
            { reopen, deletion },
          );
          expect(lastFirst).toEqual(tableFirst);
          if (table === "accept" || last === "reject")
            expect(tableFirst).toEqual(await direct({ table, last }, deletion));
        });

  test("deleting both in either listed order leaves what separate calls leave", async () => {
    const earlier = await reviewerOf(await original(), "Earlier");
    expect(apply(earlier, deleteTable(earlier), "tracked-changes")).toEqual([]);
    const bytes = await earlier.toBuffer();
    for (const operations of [DELETE_BOTH, DELETE_BOTH.toReversed()])
      // oxlint-disable-next-line no-await-in-loop -- one case at a time
      await expectBatchEqualsReplay({
        bytes,
        mode: "tracked-changes",
        author: "Editor",
        operations,
      });
  });
});
