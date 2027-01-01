import { afterAll, beforeAll, expect, setSystemTime, test } from "bun:test";

import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

beforeAll(() => setSystemTime(new Date("2026-01-01T12:00:00Z")));
afterAll(() => setSystemTime());

const apply = (
  reviewer: FolioDocxReviewer,
  mode: "direct" | "suggested" | "tracked-changes",
  operations: readonly FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...operations],
    },
    {
      snapshot: reviewer.snapshot(),
      undefinedReferences: "refuse",
    },
  );

const sigAfter = (blockId: string, id = "sig"): FolioDocumentOperation => ({
  id,
  type: "insertSignatureTable",
  blockId,
  position: "after",
  parties: [{ name: "Party", signatories: [] }],
});

const acceptAllSuggestions = (
  reviewer: FolioDocxReviewer,
  appliedIds: readonly string[],
) => {
  for (const id of appliedIds) {
    reviewer.acceptSuggestion(id);
  }
  reviewer.acceptAll();
  return reviewer.getContent().map(({ text }) => text);
};

const assertMatchesDirectAndRestores = async (
  sourceBytes: ArrayBuffer,
  makeOps: (ids: readonly string[]) => readonly FolioDocumentOperation[],
  expectedSourceTexts: readonly string[],
) => {
  const direct = await FolioDocxReviewer.fromBuffer(sourceBytes.slice(0), {
    session: "canonical",
  });
  const ids = direct.getContent().map(({ id }) => id);
  const directRes = apply(direct, "direct", makeOps(ids));
  expect(directRes.skipped).toEqual([]);
  const directTexts = direct.getContent().map(({ text }) => text);

  const suggested = await FolioDocxReviewer.fromBuffer(sourceBytes.slice(0), {
    session: "canonical",
  });
  const sugRes = apply(suggested, "suggested", makeOps(ids));
  expect(sugRes.skipped).toEqual([]);
  expect(sugRes.applied.map(({ id }) => id).sort()).toEqual(
    directRes.applied.map(({ id }) => id).sort(),
  );
  expect(
    acceptAllSuggestions(
      suggested,
      sugRes.applied.map(({ id }) => id),
    ),
  ).toEqual(directTexts);

  const forReject = await FolioDocxReviewer.fromBuffer(sourceBytes.slice(0), {
    session: "canonical",
  });
  apply(forReject, "suggested", makeOps(ids));
  forReject.rejectAll();
  expect(forReject.getContent().map(({ text }) => text)).toEqual([
    ...expectedSourceTexts,
  ]);
};

test("full and shrunk signature-table batches with a replay window do not throw and match direct", async () => {
  const source = await paragraphsDocx([
    [textRun("A")],
    [textRun("B")],
    [textRun("C")],
  ]);

  // Full 6-op case
  await assertMatchesDirectAndRestores(
    source,
    ([a, b, c]) => [
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "w0", type: "insertAfterBlock", blockId: a ?? "", text: "w0" },
      sigAfter(c ?? ""),
      { id: "w1", type: "insertAfterBlock", blockId: b ?? "", text: "w1" },
      { id: "w2", type: "insertBeforeBlock", blockId: a ?? "", text: "w2" },
      { id: "w3", type: "insertBeforeBlock", blockId: b ?? "", text: "w3" },
    ],
    ["A", "B", "C"],
  );

  // Shrunk 5-op throw case
  await assertMatchesDirectAndRestores(
    source,
    ([a, b, c]) => [
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "w0", type: "insertAfterBlock", blockId: a ?? "", text: "w0" },
      sigAfter(c ?? ""),
      { id: "w1", type: "insertAfterBlock", blockId: b ?? "", text: "w1" },
      { id: "w3", type: "insertBeforeBlock", blockId: b ?? "", text: "w3" },
    ],
    ["A", "B", "C"],
  );
});

test("shrunk skip cases (single and x+y after predecessor) apply and match direct", async () => {
  const source2 = await paragraphsDocx([[textRun("A")], [textRun("B")]]);
  await assertMatchesDirectAndRestores(
    source2,
    ([a, b]) => [
      { id: "delB", type: "deleteBlock", blockId: b ?? "" },
      { id: "x", type: "insertAfterBlock", blockId: a ?? "", text: "x" },
      sigAfter(b ?? ""),
    ],
    ["A", "B"],
  );
  await assertMatchesDirectAndRestores(
    source2,
    ([a, b]) => [
      { id: "delB", type: "deleteBlock", blockId: b ?? "" },
      { id: "x", type: "insertAfterBlock", blockId: a ?? "", text: "x" },
      { id: "y", type: "insertAfterBlock", blockId: a ?? "", text: "y" },
      sigAfter(b ?? ""),
    ],
    ["A", "B"],
  );

  const source3 = await paragraphsDocx([
    [textRun("A")],
    [textRun("B")],
    [textRun("C")],
  ]);
  // [delC, x and y after B, sig after C] alone and with a second group in the window
  await assertMatchesDirectAndRestores(
    source3,
    ([_a, b, c]) => [
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "x", type: "insertAfterBlock", blockId: b ?? "", text: "x" },
      { id: "y", type: "insertAfterBlock", blockId: b ?? "", text: "y" },
      sigAfter(c ?? ""),
    ],
    ["A", "B", "C"],
  );
  await assertMatchesDirectAndRestores(
    source3,
    ([a, b, c]) => [
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "m", type: "insertBeforeBlock", blockId: b ?? "", text: "m" },
      { id: "n", type: "insertAfterBlock", blockId: a ?? "", text: "n" },
      { id: "x", type: "insertAfterBlock", blockId: b ?? "", text: "x" },
      { id: "y", type: "insertAfterBlock", blockId: b ?? "", text: "y" },
      sigAfter(c ?? ""),
    ],
    ["A", "B", "C"],
  );
});

test("when the trailing table insertion is declined, delC still retires B and x+y keep request order", async () => {
  const source = await paragraphsDocx([
    [textRun("A")],
    [textRun("B")],
    [textRun("C")],
  ]);
  const rev = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    session: "canonical",
  });
  const [_a, b, c] = rev.getContent();
  expect(b && c).toBeTruthy();
  // insertTable is declined in suggested mode (unsupportedMode), so C remains
  // the last block when delC runs and delC genuinely retires B's break.
  const res = apply(rev, "suggested", [
    { id: "delC", type: "deleteBlock", blockId: c!.id },
    {
      id: "tbl",
      type: "insertTable",
      blockId: c!.id,
      position: "after",
      rows: [["H"], ["V"]],
    },
    { id: "x", type: "insertAfterBlock", blockId: b!.id, text: "x" },
    { id: "y", type: "insertAfterBlock", blockId: b!.id, text: "y" },
  ]);
  expect(res.skipped).toEqual([{ id: "tbl", reason: "unsupportedMode" }]);
  expect(res.applied.map(({ id }) => id).sort()).toEqual(["delC", "x", "y"]);
  expect(
    acceptAllSuggestions(
      rev,
      res.applied.map(({ id }) => id),
    ),
  ).toEqual(["A", "B", "x", "y"]);
});

test("trailing paragraph after C, deletion of last two paragraphs, and tracked-changes insertTable match direct", async () => {
  const source = await paragraphsDocx([
    [textRun("A")],
    [textRun("B")],
    [textRun("C")],
  ]);
  // Trailing paragraph after C in suggested mode
  await assertMatchesDirectAndRestores(
    source,
    ([_a, b, c]) => [
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "tail", type: "insertAfterBlock", blockId: c ?? "", text: "Tail" },
      { id: "x", type: "insertAfterBlock", blockId: b ?? "", text: "x" },
      { id: "y", type: "insertAfterBlock", blockId: b ?? "", text: "y" },
    ],
    ["A", "B", "C"],
  );

  // Deletion of last two paragraphs (B and C) with signature table after C
  await assertMatchesDirectAndRestores(
    source,
    ([a, b, c]) => [
      { id: "delB", type: "deleteBlock", blockId: b ?? "" },
      { id: "delC", type: "deleteBlock", blockId: c ?? "" },
      { id: "x", type: "insertAfterBlock", blockId: a ?? "", text: "x" },
      sigAfter(c ?? ""),
    ],
    ["A", "B", "C"],
  );

  // tracked-changes with insertTable after C matches direct
  const direct = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    session: "canonical",
  });
  const [_a, b, c] = direct.getContent();
  const ops: FolioDocumentOperation[] = [
    { id: "delC", type: "deleteBlock", blockId: c!.id },
    {
      id: "tbl",
      type: "insertTable",
      blockId: c!.id,
      position: "after",
      rows: [["H"], ["V"]],
    },
    { id: "x", type: "insertAfterBlock", blockId: b!.id, text: "x" },
  ];
  expect(apply(direct, "direct", ops).skipped).toEqual([]);
  const tracked = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    session: "canonical",
  });
  expect(apply(tracked, "tracked-changes", ops).skipped).toEqual([]);
  tracked.acceptAll();
  expect(tracked.getContent().map(({ text }) => text)).toEqual(
    direct.getContent().map(({ text }) => text),
  );
});

test("table cell as story end: deleting last cell paragraph with a trailing paragraph matches direct", async () => {
  const base = await FolioDocxReviewer.fromBuffer(
    (await paragraphsDocx([[textRun("Intro")]])).slice(0),
    { session: "canonical" },
  );
  const [intro] = base.getContent();
  expect(intro).toBeTruthy();
  expect(
    apply(base, "direct", [
      {
        id: "t",
        type: "insertTable",
        blockId: intro!.id,
        position: "after",
        rows: [["CellA"]],
      },
    ]).skipped,
  ).toEqual([]);
  const cellA = base.getContent().find((b) => b.text === "CellA");
  expect(cellA).toBeTruthy();
  expect(
    apply(base, "direct", [
      {
        id: "cell-b",
        type: "insertAfterBlock",
        blockId: cellA!.id,
        text: "CellB",
      },
    ]).skipped,
  ).toEqual([]);
  const cellDocBytes = await base.toBuffer();
  const expectedSource = base.getContent().map(({ text }) => text);

  await assertMatchesDirectAndRestores(
    cellDocBytes,
    (ids) => {
      // ids: [intro, CellA, CellB, ...]
      const aId = ids[1] ?? "";
      const bId = ids[2] ?? "";
      return [
        { id: "del-cell-b", type: "deleteBlock", blockId: bId },
        {
          id: "tail-cell",
          type: "insertAfterBlock",
          blockId: bId,
          text: "CellTail",
        },
        {
          id: "x-cell",
          type: "insertAfterBlock",
          blockId: aId,
          text: "CellX",
        },
        {
          id: "y-cell",
          type: "insertAfterBlock",
          blockId: aId,
          text: "CellY",
        },
      ];
    },
    expectedSource,
  );
});
