/**
 * What a document operation reports of paragraph identity, in both engines:
 * a final-paragraph deletion's identity survives a batch only while its
 * retired id is gone, a chained final deletion reports its own, and a
 * join one operation made is a plain join to every other it names.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { EditorState, type Transaction } from "prosemirror-state";

import { applyFolioDocumentOperations } from "../__tests__/reference-editor/document-operations-apply";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { schema } from "../prosemirror/schema";
import { FolioDocxReviewer } from "./headless";
import { createFolioAIEditSnapshot } from "./snapshot";

const [A, B, C] = ["0000000A", "0000000B", "0000000C"] as const;
const TEXTS = { [A]: "Alpha", [B]: "Bravo", [C]: "Charlie" } as const;

type Applied = {
  result: FolioDocumentOperationResult;
  ids: readonly string[];
};

const viaReference = (
  mode: FolioDocumentOperationMode,
  operations: FolioDocumentOperation[],
): Applied => {
  const view = {
    state: EditorState.create({
      schema,
      doc: schema.node(
        "doc",
        null,
        [A, B, C].map((paraId) =>
          schema.node("paragraph", { paraId }, [schema.text(TEXTS[paraId])]),
        ),
      ),
    }),
    dispatch(transaction: Transaction) {
      view.state = view.state.apply(transaction);
    },
  };
  const result = applyFolioDocumentOperations({
    undefinedReferences: "refuse",
    view,
    snapshot: createFolioAIEditSnapshot(view.state.doc),
    batch: {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
  });
  const ids: string[] = [];
  view.state.doc.forEach((node) => {
    const id: unknown = node.attrs["paraId"];
    if (typeof id === "string") ids.push(id);
  });
  return { result, ids };
};

const openCanonical = async (): Promise<FolioDocxReviewer> =>
  FolioDocxReviewer.fromBuffer(
    await createDocx({
      package: {
        document: {
          content: [A, B, C].map((paraId) => ({
            type: "paragraph",
            paraId,
            content: [
              { type: "run", content: [{ type: "text", text: TEXTS[paraId] }] },
            ],
          })),
        },
      },
    }),
    { author: "Reviewer", session: "canonical" },
  );

const applyTo = (
  reviewer: FolioDocxReviewer,
  mode: FolioDocumentOperationMode,
  operations: FolioDocumentOperation[],
): Applied => {
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  return { result, ids: reviewer.snapshot().blocks.map(({ id }) => id) };
};

const viaCanonical = async (
  mode: FolioDocumentOperationMode,
  operations: FolioDocumentOperation[],
): Promise<Applied> => applyTo(await openCanonical(), mode, operations);

const identityOf = ({ result }: Applied, id: string) =>
  (
    result.applied.find((entry) => entry.id === id) ??
    panic("The operation did not apply", { id })
  ).paragraphIdentity;

describe("final-paragraph deletion identities in a direct batch", () => {
  const deleteFinal: FolioDocumentOperation = {
    id: "final",
    type: "deleteBlock",
    blockId: C,
  };

  // Step 6 removes the pre-batch planner from the reference editor; until then,
  // reference reorders `[deleteFinal, insert]` as `[insert, deleteFinal]` and
  // reports `retained` when `B` survives.
  const expectedFinalIdentity = (
    engine: "reference" | "canonical",
    order: "insert-first" | "delete-first",
  ) => {
    if (engine === "reference") {
      return { type: "retained" as const, blockId: C };
    }
    if (order === "delete-first") {
      return {
        type: "deletedFinalHoldsPrevious" as const,
        blockId: C,
        retiredBlockId: B,
      };
    }
    return {
      type: "deletedFinalHoldsPrevious" as const,
      blockId: C,
      retiredBlockId: expect.any(String),
    };
  };

  for (const order of ["insert-first", "delete-first"] as const) {
    test.each([
      ["reference", viaReference],
      ["canonical", viaCanonical],
    ] as const)(
      `final-paragraph deletion with insertBefore reports its identity (${order}, %s)`,
      async (engine, apply) => {
        const insertBefore: FolioDocumentOperation = {
          id: "insert",
          type: "insertBeforeBlock",
          blockId: C,
          text: "X",
        };
        const operations =
          order === "insert-first"
            ? [insertBefore, deleteFinal]
            : [deleteFinal, insertBefore];
        const applied = await apply("direct", operations);
        expect(identityOf(applied, "final")).toEqual(
          expectedFinalIdentity(engine, order),
        );
        if (order === "insert-first" || engine === "reference") {
          expect(applied.ids).toContain(B);
        } else {
          expect(applied.ids).not.toContain(B);
        }
      },
    );
  }

  // The canonical engine runs the two deletions in another order today; the
  // batch contract replay lists that case.
  test("a second final deletion reports its own (reference)", () => {
    const applied = viaReference("direct", [
      deleteFinal,
      { id: "next", type: "deleteBlock", blockId: B },
    ]);
    expect(applied.ids).toEqual([C]);
    expect(identityOf(applied, "next")).toEqual({
      type: "deletedFinalHoldsPrevious",
      blockId: C,
      retiredBlockId: A,
    });
  });
});

describe("a tracked batch beside a pending inserted paragraph", () => {
  const insertBefore = async (blockId: string) => {
    const reviewer = await openCanonical();
    applyTo(reviewer, "tracked-changes", [
      { id: "insert", type: "insertBeforeBlock", blockId, text: "Put" },
    ]);
    const inserted =
      reviewer.snapshot().blocks.find(({ text }) => text === "Put") ??
      panic("The insertion put in no paragraph");
    return { reviewer, inserted: inserted.id };
  };

  test("reports a join another operation made as a join", async () => {
    const { reviewer, inserted } = await insertBefore(B);
    // The merge takes the inserted paragraph's mark at once; Bravo, whose
    // deletion is pending review, keeps its id and holds the joined words.
    const applied = applyTo(reviewer, "tracked-changes", [
      { id: "bravo", type: "deleteBlock", blockId: B },
      {
        id: "inserted",
        type: "mergeBlockWithNext",
        blockId: inserted,
        separator: " ",
      },
    ]);
    expect(applied.result.skipped).toEqual([]);
    expect(applied.ids).not.toContain(inserted);
    // Under listed-order execution (batch contract §3.1), `inserted`
    // (`mergeBlockWithNext`) runs after `bravo` and reports the join receipt.
    expect(identityOf(applied, "inserted")).toEqual({
      type: "joined",
      blockId: B,
      retiredBlockId: inserted,
    });
  });

  test("a final-paragraph deletion that takes its mark holds its words", async () => {
    const { reviewer, inserted } = await insertBefore(C);
    const applied = applyTo(reviewer, "tracked-changes", [
      { id: "final", type: "deleteBlock", blockId: C },
    ]);
    expect(applied.ids).toEqual([A, B, C]);
    expect(identityOf(applied, "final")).toEqual({
      type: "deletedFinalHoldsPrevious",
      blockId: C,
      retiredBlockId: inserted,
    });
  });
});
