import { panic } from "better-result";
import { expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import {
  DOCUMENT_OP_TYPES,
  type InsertBlocksOp,
  OP_STORIES,
} from "@stll/docx-core/ops";

import { canonicalOperationStagingAccess } from "../internal/canonicalOperationStaging";
import {
  markupViewSources,
  markupViewStateSources,
} from "../prosemirror/conversion/markupViewSource";
import { readModel } from "../types/documentModel";
import { CANONICAL_ADMISSION } from "./canonicalLockGuard";
import {
  createCanonicalSession,
  publishCanonicalProjection,
} from "./canonicalSession";

test("insertion staging owns the verified operation and rejects foreign or stale results", () => {
  const session = createCanonicalSession({
    package: {
      document: {
        content: [{ type: "paragraph", paraId: "00000001", content: [] }],
      },
    },
  }).unwrap();
  const source = readModel(session.document);
  const blockId =
    session.projection.firstParagraph?.blockId ??
    panic("The fixture has no paragraph anchor.");
  const state = EditorState.create({ doc: session.projection.doc });
  const conversion = markupViewSources.get(state.doc)?.options;
  expect(conversion?.blockCache).toBeDefined();
  const selection = session.projection.selectionAt(state).unwrap();
  const text = { type: "text" as const, text: "Verified." };
  const block = {
    type: "paragraph",
    paraId: blockId,
    content: [{ type: "run", content: [text] }],
  } satisfies InsertBlocksOp["blocks"][number];
  const op = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId },
    blocks: [block],
  } satisfies InsertBlocksOp;
  expect(() =>
    Reflect.apply(session.beginVerifiedOperationStaging, session, [Symbol()]),
  ).toThrow("Only the public-operation compiler");
  const staging = session.beginVerifiedOperationStaging(
    canonicalOperationStagingAccess,
    CANONICAL_ADMISSION.edit,
  );
  expect(staging.applyBatch(source, [op]).isErr()).toBe(true);
  block.paraId = "001ABCDE";
  const verified = staging.applyBatch(source, [op]).unwrap();
  expect(staging.append([{ ...verified }])).toBe(false);
  block.paraId = "001ABCDF";
  text.text = "Mutated.";
  expect(staging.append([verified])).toBe(true);
  const commit = staging.prepare(state, selection).unwrap();
  expect(commit.batches).toEqual([
    [
      {
        ...op,
        blocks: [
          {
            ...block,
            paraId: "001ABCDE",
            content: [
              { type: "run", content: [{ type: "text", text: "Verified." }] },
            ],
          },
        ],
      },
    ],
  ]);
  expect(commit.touched.inserted).toEqual(["001ABCDE"]);
  const published = publishCanonicalProjection({
    session,
    state,
    commit,
  }).unwrap();
  const publishedConversion = markupViewStateSources.get(
    published.state,
  )?.options;
  expect(publishedConversion?.blockCache === conversion?.blockCache).toBe(true);
  expect(publishedConversion?.textBoxGroupSalt).toBe(
    conversion?.textBoxGroupSalt,
  );
  const stale = staging.prepare(state, selection);
  if (stale.isOk()) panic("The previous version's staging should be stale.");
  expect(stale.error.message).toContain("stale canonical document");
});

test("atomic staging append rejects a broken chain without mutating staging and matches un-staged commit", () => {
  const seed = {
    package: {
      document: {
        content: [
          {
            type: "paragraph" as const,
            paraId: "00000001",
            content: [
              {
                type: "run" as const,
                content: [{ type: "text" as const, text: "Alpha" }],
              },
            ],
          },
        ],
      },
    },
  };
  const stagedSession = createCanonicalSession(seed).unwrap();
  const unstagedSession = createCanonicalSession(seed).unwrap();
  const source = readModel(stagedSession.document);
  const state = EditorState.create({ doc: stagedSession.projection.doc });
  const selection = stagedSession.projection.selectionAt(state).unwrap();

  const op1: InsertBlocksOp = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: "00000001" },
    blocks: [
      {
        type: "paragraph",
        paraId: "00000002",
        content: [{ type: "run", content: [{ type: "text", text: "Bravo" }] }],
      },
    ],
  };
  const op2: InsertBlocksOp = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "after", blockId: "00000001" },
    blocks: [
      {
        type: "paragraph",
        paraId: "00000003",
        content: [
          { type: "run", content: [{ type: "text", text: "Charlie" }] },
        ],
      },
    ],
  };

  const staging = stagedSession.beginVerifiedOperationStaging(
    canonicalOperationStagingAccess,
    CANONICAL_ADMISSION.edit,
  );
  const step1 = staging.applyBatch(source, [op1]).unwrap();
  // step2 applies against `source` instead of `step1.document`, so it does not follow step1.
  const brokenStep2 = staging.applyBatch(source, [op2]).unwrap();

  // Appending [step1, brokenStep2] must fail atomically without consuming step1.
  expect(staging.append([step1, brokenStep2])).toBe(false);
  // Staging is unchanged, so step1 can still be appended on its own.
  expect(staging.append([step1])).toBe(true);
  const stagedCommit = staging.prepare(state, selection).unwrap();

  const unstagedState = EditorState.create({
    doc: unstagedSession.projection.doc,
  });
  const unstagedSelection = unstagedSession.projection
    .selectionAt(unstagedState)
    .unwrap();
  const unstagedCommit = unstagedSession
    .beginVerifiedOperationStaging(
      canonicalOperationStagingAccess,
      CANONICAL_ADMISSION.edit,
    )
    .prepareBatches(unstagedState, [{ ops: [op1] }], unstagedSelection)
    .unwrap();

  expect(stagedCommit.projection.doc.toJSON()).toEqual(
    unstagedCommit.projection.doc.toJSON(),
  );
  expect(stagedCommit.batches).toEqual(unstagedCommit.batches);
});
