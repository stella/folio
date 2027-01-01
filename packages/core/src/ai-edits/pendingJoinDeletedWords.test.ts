import { afterAll, beforeAll, expect, setSystemTime, test } from "bun:test";

import {
  applyDocumentOp,
  DOCUMENT_OP_TYPES,
  type InsertBlocksOp,
  OP_STORIES,
} from "@stll/docx-core/ops";

import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { FolioDocxReviewer } from "./headless";
import { joinRunsParagraphsInto } from "./pendingJoin";

beforeAll(() => setSystemTime(new Date("2026-01-01T12:00:00Z")));
afterAll(() => setSystemTime());

const ALL_MODES = ["direct", "suggested", "tracked-changes"] as const;
type Mode = (typeof ALL_MODES)[number];

const apply = (
  reviewer: FolioDocxReviewer,
  mode: Mode,
  operations: readonly FolioDocumentOperation[],
) => {
  const result = reviewer.applyDocumentOperations(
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
  expect(result.skipped).toEqual([]);
  return result;
};

const texts = (reviewer: FolioDocxReviewer) =>
  reviewer.getContent().map((block) => block.text);

/**
 * Build the base state:
 * - A: empty paragraph whose paragraph mark is pending deletion
 * - B: paragraph holding deleted words whose paragraph mark is pending deletion
 * - C: live paragraph ("C")
 */
const buildEmptyThenDeletedState = async () => {
  const source = await paragraphsDocx([
    [textRun("Alpha")],
    [textRun("Beta")],
    [textRun("C")],
  ]);
  const base = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [a, b, c] = base.getContent();
  expect(a && b && c).toBeTruthy();
  apply(base, "tracked-changes", [
    { id: "del-a", type: "deleteBlock", blockId: a!.id },
  ]);
  for (const change of base.getChanges()) {
    if (change.type === "deletion" && change.text.length > 0) {
      expect(base.acceptChange(change.id)).toBe(true);
    }
  }
  const beforeB = new Set(base.getChanges().map((ch) => ch.id));
  apply(base, "tracked-changes", [
    { id: "del-b", type: "deleteBlock", blockId: b!.id },
  ]);
  const bChangeIds = new Set(
    base
      .getChanges()
      .map((ch) => ch.id)
      .filter((id) => !beforeB.has(id)),
  );
  const bytes = await base.toBuffer();
  return { bytes, aId: a!.id, bId: b!.id, cId: c!.id, bChangeIds };
};

const rejectOnly = (reviewer: FolioDocxReviewer, ids: ReadonlySet<number>) => {
  for (const ch of reviewer.getChanges()) {
    if (ids.has(ch.id)) expect(reviewer.rejectChange(ch.id)).toBe(true);
  }
};

// All 4 cases x 3 modes x (live, acceptAll, rejectAll, reject only B's deletion).
for (const mode of ALL_MODES) {
  test(`insertBefore(C) stays beside C across deleted-words B (${mode})`, async () => {
    const { bytes, cId, bChangeIds } = await buildEmptyThenDeletedState();
    const run = async () => {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      apply(rev, mode, [
        { id: "o1", type: "insertBeforeBlock", blockId: cId, text: "Invoice." },
      ]);
      return rev;
    };

    const live = await run();
    expect(texts(live)).toEqual(["", "", "Invoice.", "C"]);

    const acc = await run();
    acc.acceptAll();
    expect(texts(acc)).toEqual(["Invoice.", "C"]);

    const rej = await run();
    rej.rejectAll();
    expect(texts(rej)).toEqual(
      mode === "direct" ? ["", "Beta", "Invoice.", "C"] : ["", "Beta", "C"],
    );

    const rejB = await run();
    rejectOnly(rejB, bChangeIds);
    expect(texts(rejB)).toEqual(["", "Beta", "Invoice.", "C"]);
  });

  test(`insertBefore(B) stays before B (${mode})`, async () => {
    const { bytes, bId, bChangeIds } = await buildEmptyThenDeletedState();
    const run = async () => {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      apply(rev, mode, [
        { id: "o2", type: "insertBeforeBlock", blockId: bId, text: "Payment." },
      ]);
      return rev;
    };

    const live = await run();
    expect(texts(live)).toEqual(["", "Payment.", "", "C"]);

    const acc = await run();
    acc.acceptAll();
    expect(texts(acc)).toEqual(["Payment.", "C"]);

    const rej = await run();
    rej.rejectAll();
    expect(texts(rej)).toEqual(
      mode === "direct" ? ["", "Payment.", "Beta", "C"] : ["", "Beta", "C"],
    );

    const rejB = await run();
    rejectOnly(rejB, bChangeIds);
    expect(texts(rejB)).toEqual(["", "Payment.", "Beta", "C"]);
  });

  for (const [label, order] of [
    ["[insertBefore(C), insertBefore(B)]", ["c", "b"]],
    ["[insertBefore(B), insertBefore(C)]", ["b", "c"]],
  ] as const) {
    test(`${label} keeps each insertion on its own side of B (${mode})`, async () => {
      const { bytes, bId, cId, bChangeIds } =
        await buildEmptyThenDeletedState();
      const byKey: Record<"b" | "c", FolioDocumentOperation> = {
        c: {
          id: "o1",
          type: "insertBeforeBlock",
          blockId: cId,
          text: "Invoice.",
        },
        b: {
          id: "o2",
          type: "insertBeforeBlock",
          blockId: bId,
          text: "Payment.",
        },
      };
      const run = async () => {
        const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
          author: "Reviewer",
          session: "canonical",
        });
        apply(
          rev,
          mode,
          order.map((k) => byKey[k]),
        );
        return rev;
      };

      const live = await run();
      expect(texts(live)).toEqual(["", "Payment.", "", "Invoice.", "C"]);

      const acc = await run();
      acc.acceptAll();
      expect(texts(acc)).toEqual(["Payment.", "Invoice.", "C"]);

      const rej = await run();
      rej.rejectAll();
      expect(texts(rej)).toEqual(
        mode === "direct"
          ? ["", "Payment.", "Beta", "Invoice.", "C"]
          : ["", "Beta", "C"],
      );

      const rejB = await run();
      rejectOnly(rejB, bChangeIds);
      expect(texts(rejB)).toEqual(["", "Payment.", "Beta", "Invoice.", "C"]);
    });
  }

  test(`forward direction: insertAfter(A) stays beside A and does not cross deleted-words B or live C (${mode})`, async () => {
    const { bytes, aId, bChangeIds } = await buildEmptyThenDeletedState();
    const run = async () => {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      apply(rev, mode, [
        { id: "after-a", type: "insertAfterBlock", blockId: aId, text: "New." },
      ]);
      return rev;
    };

    const live = await run();
    expect(texts(live)).toEqual(["", "New.", "", "C"]);

    const acc = await run();
    acc.acceptAll();
    expect(texts(acc)).toEqual(["New.", "C"]);

    const rejB = await run();
    rejectOnly(rejB, bChangeIds);
    expect(texts(rejB)).toEqual(["", "New.", "Beta", "C"]);
  });

  test(`tables: ${mode === "suggested" ? "insertSignatureTable" : "insertTable"} before C stays before C, after A stays after A (${mode})`, async () => {
    const { bytes, aId, cId, bChangeIds } = await buildEmptyThenDeletedState();
    const makeTableOp = (
      id: string,
      blockId: string,
      position: "before" | "after",
    ): FolioDocumentOperation =>
      mode === "suggested"
        ? {
            id,
            type: "insertSignatureTable",
            blockId,
            position,
            parties: [{ name: "Col", signatories: [] }],
          }
        : {
            id,
            type: "insertTable",
            blockId,
            position,
            rows: [["Col"], ["Cell"]],
          };

    const beforeC = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(beforeC, mode, [makeTableOp("t-before-c", cId, "before")]);
    rejectOnly(beforeC, bChangeIds);
    const beforeCTexts = texts(beforeC);
    expect(beforeCTexts.indexOf("Beta")).toBeLessThan(
      beforeCTexts.indexOf("Col"),
    );
    expect(beforeCTexts.indexOf("Col")).toBeLessThan(beforeCTexts.indexOf("C"));

    const afterA = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(afterA, mode, [makeTableOp("t-after-a", aId, "after")]);
    rejectOnly(afterA, bChangeIds);
    const afterATexts = texts(afterA);
    expect(afterATexts.indexOf("Col")).toBeGreaterThan(0);
    expect(afterATexts.indexOf("Col")).toBeLessThan(
      afterATexts.indexOf("Beta"),
    );
  });
}

test("[empty E, live H, deleted D, live B]: insertBefore(B) still lands before E because live words from H cross D", async () => {
  const source = await paragraphsDocx([
    [textRun("E")],
    [textRun("H")],
    [textRun("D")],
    [textRun("B")],
  ]);
  const base = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [e, h, d, b] = base.getContent();
  expect(e && h && d && b).toBeTruthy();

  // Make E empty with mark pending deletion.
  apply(base, "tracked-changes", [
    { id: "del-e", type: "deleteBlock", blockId: e!.id },
  ]);
  for (const ch of base.getChanges()) {
    if (ch.type === "deletion" && ch.text.length > 0) base.acceptChange(ch.id);
  }
  // Delete D (holds deleted words + mark pending deletion) and merge H with D so H's mark is pending deletion.
  apply(base, "tracked-changes", [
    { id: "del-d", type: "deleteBlock", blockId: d!.id },
  ]);
  apply(base, "tracked-changes", [
    { id: "merge-h", type: "mergeBlockWithNext", blockId: h!.id },
  ]);

  const bytes = await base.toBuffer();
  for (const mode of ALL_MODES) {
    const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(rev, mode, [
      { id: "ins", type: "insertBeforeBlock", blockId: b!.id, text: "Before." },
    ]);
    // Live words of H run through D into B, and empty E sits directly before H -> lands before E.
    expect(texts(rev)[0]).toBe("Before.");
  }
});

test("[empty M, live C] directly beside C (no deleted words between) stays unchanged", async () => {
  const source = await paragraphsDocx([[textRun("M")], [textRun("C")]]);
  const base = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [m, c] = base.getContent();
  expect(m && c).toBeTruthy();
  apply(base, "tracked-changes", [
    { id: "del-m", type: "deleteBlock", blockId: m!.id },
  ]);
  for (const ch of base.getChanges()) {
    if (ch.type === "deletion" && ch.text.length > 0) base.acceptChange(ch.id);
  }
  const bytes = await base.toBuffer();

  const beforeC = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  apply(beforeC, "tracked-changes", [
    { id: "ins-b", type: "insertBeforeBlock", blockId: c!.id, text: "New." },
  ]);
  expect(texts(beforeC)).toEqual(["New.", "", "C"]);

  const afterM = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  apply(afterM, "tracked-changes", [
    { id: "ins-a", type: "insertAfterBlock", blockId: m!.id, text: "New." },
  ]);
  expect(texts(afterM)).toEqual(["", "C", "New."]);
});

test("saved InsertBlocksOp recorded before this change replays identically via applyDocumentOp", async () => {
  const { bytes, aId } = await buildEmptyThenDeletedState();
  const parsed = await parseDocx(bytes, { preloadFonts: false });
  // A stored InsertBlocksOp carries its resolved TableInsertionPoint (`at`) directly
  // and never consults pendingJoin.ts on replay.
  const recordedOp: InsertBlocksOp = {
    type: DOCUMENT_OP_TYPES.INSERT_BLOCKS,
    story: OP_STORIES.MAIN,
    at: { type: "before", blockId: aId },
    blocks: [
      {
        type: "paragraph",
        paraId: "12345678",
        content: [
          { type: "run", content: [{ type: "text", text: "Stored." }] },
        ],
      },
    ],
  };
  const applied = applyDocumentOp(parsed, recordedOp);
  expect(applied.isOk()).toBe(true);
  if (applied.isOk()) {
    const firstBlock = applied.value.document.package.document.content[0];
    expect(firstBlock?.type).toBe("paragraph");
    if (firstBlock?.type === "paragraph") {
      expect(firstBlock.paraId).toBe("12345678");
    }
  }
});

// Live non-text content (page break, bookmark, image, text box, footnote ref mark)
// is NOT deleted words and must not part the gap.
const PAGE_BREAK_RUN = {
  type: "run" as const,
  content: [{ type: "break" as const, breakType: "page" as const }],
};
const BOOKMARK_CONTENT = [
  { type: "bookmarkStart" as const, id: 1, name: "LiveBookmark" },
  { type: "bookmarkEnd" as const, id: 1 },
];
const INLINE_IMAGE_RUN = {
  type: "run" as const,
  content: [
    {
      type: "drawing" as const,
      image: {
        type: "image" as const,
        src: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
        docPrName: "Pic",
        size: { width: 914_400, height: 457_200 },
        wrap: { type: "inline" as const },
      },
    },
  ],
};
const textBoxRun = (deletedWords = false) => ({
  type: "run" as const,
  content: [
    {
      type: "shape" as const,
      shape: {
        type: "shape" as const,
        shapeType: "textBox" as const,
        id: "42",
        name: "Carried box",
        size: { width: 1_828_800, height: 914_400 },
        position: {
          horizontal: { relativeTo: "column" as const, posOffset: 0 },
          vertical: { relativeTo: "paragraph" as const, posOffset: 0 },
        },
        wrap: { type: "square" as const, wrapText: "bothSides" as const },
        textBody: {
          content: [
            {
              type: "paragraph" as const,
              paraId: "34000001",
              content: deletedWords
                ? [
                    {
                      type: "deletion" as const,
                      info: { id: 9, author: "Reviewer" },
                      content: [textRun("Box words.")],
                    },
                  ]
                : [textRun("Box words.")],
            },
          ],
        },
      },
    },
  ],
});

const deletedMark = (id: number) => ({
  kind: "del" as const,
  info: { id, author: "Reviewer" },
});

/**
 * Build `[E, liveNoText, L]` where E is empty with mark pending deletion,
 * `liveNoText` holds live non-text content with mark pending deletion, and L is live.
 */
const buildEmptyThenLiveNoText = async (liveNoText: readonly unknown[]) => {
  const source = await paragraphsDocx([
    [textRun("E")],
    liveNoText as never,
    [textRun("L")],
  ]);
  const rev = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [e, mid, l] = rev.getContent();
  expect(e && mid && l).toBeTruthy();
  apply(rev, "tracked-changes", [
    { id: "del-e", type: "deleteBlock", blockId: e!.id },
  ]);
  for (const ch of rev.getChanges()) {
    if (ch.type === "deletion" && ch.text.length > 0) rev.acceptChange(ch.id);
  }
  apply(rev, "tracked-changes", [
    { id: "merge-mid", type: "mergeBlockWithNext", blockId: mid!.id },
  ]);
  return {
    bytes: await rev.toBuffer(),
    eId: e!.id,
    midId: mid!.id,
    lId: l!.id,
  };
};

for (const [label, content] of [
  ["page break", [PAGE_BREAK_RUN]],
  ["bookmark", BOOKMARK_CONTENT],
  ["image", [INLINE_IMAGE_RUN]],
] as const) {
  test(`[E, ${label}, L]: insertBefore(L) and insertTable before L cross live ${label} to before E`, async () => {
    const { bytes, lId } = await buildEmptyThenLiveNoText(content);

    for (const mode of ["tracked-changes", "suggested"] as const) {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      apply(rev, mode, [
        { id: "ins", type: "insertBeforeBlock", blockId: lId, text: "n0" },
      ]);
      // n0 lands before E (not between live non-text content and L).
      expect(texts(rev)[0]).toBe("n0");
      for (const a of ["ins"]) rev.acceptSuggestion(a);
      rev.acceptAll();
      expect(texts(rev)).toEqual(["n0", "L"]);
    }

    // Table before L is placed (not refused with pendingParagraphMarkDeletion).
    const forTable = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(forTable, "tracked-changes", [
      {
        id: "tbl",
        type: "insertTable",
        blockId: lId,
        position: "before",
        rows: [["H"], ["V"]],
      },
    ]);
    expect(texts(forTable)[0]).toBe("H");
  });
}

test("[E, text box, L]: insertBefore(L) and insertTable before L cross standalone text box to before E", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            pPrMark: deletedMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "10000001",
            pPrMark: deletedMark(2),
            content: [textBoxRun(false)],
          },
          {
            type: "paragraph",
            paraId: "10000002",
            content: [textRun("L")],
          },
        ],
      },
    },
  });

  for (const mode of ALL_MODES) {
    const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    expect(texts(rev)).toContain("Box words.");
    apply(rev, mode, [
      { id: "ins", type: "insertBeforeBlock", blockId: "10000002", text: "n0" },
    ]);
    expect(texts(rev)[0]).toBe("n0");
    rev.acceptSuggestion("ins");
    rev.acceptAll();
    expect(texts(rev)).toEqual(["n0", "L", "Box words."]);
  }

  const forTable = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  apply(forTable, "tracked-changes", [
    {
      id: "tbl",
      type: "insertTable",
      blockId: "10000002",
      position: "before",
      rows: [["H"], ["V"]],
    },
  ]);
  expect(texts(forTable)[0]).toBe("H");
});

for (const deletedWords of [false, true]) {
  test(`[standalone text box (deletedWords=${String(deletedWords)}), E, D, L]: insertAfter(E) and insertTable after E keep box with L in all modes`, async () => {
    const bytes = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "10000000",
              pPrMark: deletedMark(1),
              content: [textBoxRun(deletedWords)],
            },
            {
              type: "paragraph",
              paraId: "10000001",
              pPrMark: deletedMark(2),
              content: [],
            },
            {
              type: "paragraph",
              paraId: "10000002",
              pPrMark: deletedMark(3),
              content: [
                {
                  type: "deletion",
                  info: { id: 4, author: "Reviewer" },
                  content: [textRun("D")],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "10000003",
              content: [textRun("L")],
            },
          ],
        },
      },
    });

    for (const mode of ALL_MODES) {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
        session: "canonical",
      });
      if (!deletedWords) expect(texts(rev)).toContain("Box words.");
      apply(rev, mode, [
        {
          id: "after-e",
          type: "insertAfterBlock",
          blockId: "10000001",
          text: "n0",
        },
      ]);
      rev.acceptSuggestion("after-e");
      rev.acceptAll();
      // Box stays anchored on L, and n0 follows L (not {box}n0, L).
      const expectedBoxText = deletedWords ? "" : "Box words.";
      expect(texts(rev)).toEqual(["L", expectedBoxText, "n0"]);
      const savedDoc = toProseDoc(
        await parseDocx(await rev.toBuffer(), { preloadFonts: false }),
      );
      expect(savedDoc.firstChild?.textContent).toBe("L");
    }

    const forTable = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(forTable, "tracked-changes", [
      {
        id: "tbl",
        type: "insertTable",
        blockId: "10000001",
        position: "after",
        rows: [["H"], ["V"]],
      },
    ]);
    forTable.acceptAll();
    const afterTexts = texts(forTable);
    expect(afterTexts[0]).toBe("L");
    expect(afterTexts[1]).toBe(deletedWords ? "" : "Box words.");
    expect(afterTexts.indexOf("H")).toBeGreaterThan(1);
  });
}

test("joinRunsParagraphsInto returns false for [E, D, L] and true for [E, L] and [E, page break, L]", async () => {
  const { bytes } = await buildEmptyThenDeletedState();
  const parsed = await parseDocx(bytes, { preloadFonts: false });
  const doc = toProseDoc(parsed);
  const positions: number[] = [];
  doc.forEach((node, offset) => {
    if (node.type.name === "paragraph") positions.push(offset);
  });
  const cPos = positions[2]!;
  // [empty A, deleted-words B, live C]: E does not join C across D.
  expect(
    joinRunsParagraphsInto({
      doc,
      paragraphPos: cPos,
      noteReferences: { labelOf: () => undefined },
    }),
  ).toBe(false);

  // [empty E, live page break, live L]: page break keeps content, so joinRunsParagraphsInto(L) is true.
  const { bytes: pbBytes } = await buildEmptyThenLiveNoText([PAGE_BREAK_RUN]);
  const pbDoc = toProseDoc(await parseDocx(pbBytes, { preloadFonts: false }));
  const pbPositions: number[] = [];
  pbDoc.forEach((node, offset) => {
    if (node.type.name === "paragraph") pbPositions.push(offset);
  });
  expect(
    joinRunsParagraphsInto({
      doc: pbDoc,
      paragraphPos: pbPositions[2]!,
      noteReferences: { labelOf: () => undefined },
    }),
  ).toBe(true);
});

test("[page break, E, D, L]: insertAfter(E) and insertTable after E cross D because live page break runs into E", async () => {
  const source = await paragraphsDocx([
    [PAGE_BREAK_RUN as never],
    [textRun("E")],
    [textRun("D")],
    [textRun("L")],
  ]);
  const base = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [pb, e, d, l] = base.getContent();
  expect(pb && e && d && l).toBeTruthy();
  apply(base, "tracked-changes", [
    { id: "del-e", type: "deleteBlock", blockId: e!.id },
  ]);
  for (const ch of base.getChanges()) {
    if (ch.type === "deletion" && ch.text.length > 0) base.acceptChange(ch.id);
  }
  apply(base, "tracked-changes", [
    { id: "del-d", type: "deleteBlock", blockId: d!.id },
  ]);
  apply(base, "tracked-changes", [
    { id: "merge-pb", type: "mergeBlockWithNext", blockId: pb!.id },
  ]);
  const bytes = await base.toBuffer();

  for (const mode of ["tracked-changes", "suggested"] as const) {
    const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
      session: "canonical",
    });
    apply(rev, mode, [
      { id: "after-e", type: "insertAfterBlock", blockId: e!.id, text: "n0" },
    ]);
    rev.acceptSuggestion("after-e");
    rev.acceptAll();
    expect(texts(rev)).toEqual(["L", "n0"]);
  }

  const forTable = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  apply(forTable, "tracked-changes", [
    {
      id: "tbl",
      type: "insertTable",
      blockId: e!.id,
      position: "after",
      rows: [["H"], ["V"]],
    },
  ]);
  forTable.acceptAll();
  const afterTexts = texts(forTable);
  expect(afterTexts.indexOf("L")).toBeLessThan(afterTexts.indexOf("H"));
});

test("[page break, L] without E: insertBefore(L) lands before the page break", async () => {
  const source = await paragraphsDocx([
    [PAGE_BREAK_RUN as never],
    [textRun("L")],
  ]);
  const base = await FolioDocxReviewer.fromBuffer(source.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const [pb, l] = base.getContent();
  expect(pb && l).toBeTruthy();
  apply(base, "tracked-changes", [
    { id: "merge-pb", type: "mergeBlockWithNext", blockId: pb!.id },
  ]);
  apply(base, "tracked-changes", [
    { id: "ins", type: "insertBeforeBlock", blockId: l!.id, text: "n0" },
  ]);
  expect(texts(base)[0]).toBe("n0");
});

test("footnote [D(with footnoteRef), E, D, L]: table after E lands after L (not refused)", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "10000000",
            content: [
              textRun("Body"),
              { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
            ],
          },
        ],
      },
      footnotes: [
        {
          type: "footnote",
          id: 1,
          content: [
            {
              type: "paragraph",
              paraId: "30000000",
              content: [
                {
                  type: "run",
                  content: [{ type: "noteMarker", kind: "footnote" }],
                },
                textRun("First"),
              ],
            },
            {
              type: "paragraph",
              paraId: "30000001",
              content: [textRun("Empty")],
            },
            {
              type: "paragraph",
              paraId: "30000002",
              content: [textRun("Second")],
            },
            {
              type: "paragraph",
              paraId: "30000003",
              content: [textRun("Live")],
            },
          ],
        },
      ],
    },
  });
  const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });
  const noteStory = { type: "footnote" as const, noteId: 1 };
  const noteSnap = rev.snapshotStory(noteStory);
  expect(noteSnap).toBeDefined();
  const [d1, e, d2, l] = noteSnap!.blocks;
  expect(d1 && e && d2 && l).toBeTruthy();
  const applyNote = (ops: readonly FolioDocumentOperation[]) => {
    const snap = rev.snapshotStory(noteStory);
    expect(snap).toBeDefined();
    const res = rev.applyDocumentOperationsToStory({
      story: noteStory,
      batch: {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [...ops],
      },
      snapshot: snap!,
      undefinedReferences: "refuse",
    });
    expect(res.skipped).toEqual([]);
    return res;
  };
  // Delete d1's words while keeping the footnote's own noteMarker live, and
  // mark d1's paragraph break pending deletion via mergeBlockWithNext.
  applyNote([
    {
      id: "del-d1-text",
      type: "replaceInBlock",
      blockId: d1!.id,
      find: "First",
      replace: "",
    },
    { id: "merge-d1", type: "mergeBlockWithNext", blockId: d1!.id },
  ]);
  applyNote([{ id: "del-e", type: "deleteBlock", blockId: e!.id }]);
  for (const ch of rev.getChanges()) {
    if (ch.type === "deletion" && ch.text === "Empty") rev.acceptChange(ch.id);
  }
  applyNote([{ id: "del-d2", type: "deleteBlock", blockId: d2!.id }]);
  applyNote([
    {
      id: "tbl",
      type: "insertTable",
      blockId: e!.id,
      position: "after",
      rows: [["H"], ["V"]],
    },
  ]);
  rev.acceptAll();
  const afterTexts = rev
    .snapshotStory(noteStory)!
    .blocks.map(({ text }) => text);
  expect(afterTexts).toEqual(["Live", "H", "V", ""]);
});

test("deletedC: comment on last paragraph whose break stays agrees between batch and one at a time for insertBefore and tableBefore", async () => {
  const baseBytes = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "1000000A",
            content: [textRun("Alpha")],
          },
          {
            type: "paragraph",
            paraId: "1000000B",
            content: [textRun("Bravo")],
          },
          {
            type: "paragraph",
            paraId: "1000000C",
            content: [textRun("Charlie")],
          },
        ],
      },
    },
  });
  // Delete the last paragraph C in tracked-changes: its words are deleted,
  // B's break is pending deletion (closing deletion), and C's own break stays.
  const seed = await FolioDocxReviewer.fromBuffer(baseBytes.slice(0), {
    author: "Reviewer",
  });
  seed.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations: [{ id: "del-c", type: "deleteBlock", blockId: "1000000C" }],
    },
    { snapshot: seed.snapshot(), undefinedReferences: "refuse" },
  );
  const deletedCBytes = await seed.toBuffer();

  for (const mode of ["direct", "tracked-changes"] as const) {
    for (const second of [
      {
        id: "ins",
        type: "insertBeforeBlock" as const,
        blockId: "1000000C",
        text: "Inserted",
      },
      {
        id: "tbl",
        type: "insertTable" as const,
        blockId: "1000000C",
        position: "before" as const,
        rows: [["Cell"]],
      },
    ]) {
      const comment = {
        id: "comment-c",
        type: "commentOnBlock" as const,
        blockId: "1000000C",
        comment: { text: "Note C" },
      };

      const batchRev = await FolioDocxReviewer.fromBuffer(
        deletedCBytes.slice(0),
        { author: "Reviewer" },
      );
      const batchRes = batchRev.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [comment, second],
        },
        { snapshot: batchRev.snapshot(), undefinedReferences: "refuse" },
      );

      const seqRev = await FolioDocxReviewer.fromBuffer(
        deletedCBytes.slice(0),
        { author: "Reviewer" },
      );
      const r1 = seqRev.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [comment],
        },
        { snapshot: seqRev.snapshot(), undefinedReferences: "refuse" },
      );
      const r2 = seqRev.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [second],
        },
        { snapshot: seqRev.snapshot(), undefinedReferences: "refuse" },
      );

      expect(batchRes.applied.map(({ id }) => id)).toEqual([
        ...r1.applied.map(({ id }) => id),
        ...r2.applied.map(({ id }) => id),
      ]);
      expect(
        batchRes.skipped.map(({ id, reason }) => ({ id, reason })),
      ).toEqual(
        [...r1.skipped, ...r2.skipped].map(({ id, reason }) => ({
          id,
          reason,
        })),
      );
      batchRev.acceptAll();
      seqRev.acceptAll();
      expect(batchRev.getContent().map(({ text }) => text)).toEqual(
        seqRev.getContent().map(({ text }) => text),
      );
    }
  }
});

const delMark = (id: number) => ({
  kind: "del" as const,
  info: { id, author: "Reviewer" },
});

test("A: [E, D, L] batch merge(E, '+') + tableBefore(L) keeps '+' and matches one at a time", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "1000000E",
            pPrMark: delMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "1000000D",
            pPrMark: delMark(2),
            content: [
              {
                type: "deletion",
                info: { id: 3, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "1000000C",
            content: [textRun("Live")],
          },
        ],
      },
    },
  });
  const ops = [
    {
      id: "m1",
      type: "mergeBlockWithNext" as const,
      blockId: "1000000E",
      separator: "+",
    },
    {
      id: "t1",
      type: "insertTable" as const,
      blockId: "1000000C",
      position: "before" as const,
      rows: [["Cell"]],
    },
  ];
  for (const mode of ["tracked-changes", "direct"] as const) {
    const batchRev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
    });
    const batchRes = batchRev.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: ops,
      },
      { snapshot: batchRev.snapshot(), undefinedReferences: "refuse" },
    );
    expect(batchRes.applied.map(({ id }) => id)).toEqual(["m1", "t1"]);
    expect(batchRes.skipped).toEqual([]);
    batchRev.acceptAll();
    expect(batchRev.getContent().map(({ text }) => text)).toEqual([
      "Cell",
      "+Live",
    ]);
  }
});

test("B: [L0, E, D, L] and [L0, D, L] batch merge(L0) keeps L0's words out of following insertions and tables", async () => {
  for (const includeEmpty of [true, false]) {
    const bytes = await createDocx({
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "10000000",
              content: [textRun("L0")],
            },
            ...(includeEmpty
              ? [
                  {
                    type: "paragraph" as const,
                    paraId: "1000000E",
                    pPrMark: delMark(1),
                    content: [],
                  },
                ]
              : []),
            {
              type: "paragraph",
              paraId: "1000000D",
              pPrMark: delMark(2),
              content: [
                {
                  type: "deletion",
                  info: { id: 3, author: "Reviewer" },
                  content: [textRun("Deleted")],
                },
              ],
            },
            {
              type: "paragraph",
              paraId: "1000000C",
              content: [textRun("Live")],
            },
          ],
        },
      },
    });
    const afterTarget = includeEmpty ? "1000000E" : "1000000D";
    for (const separator of [undefined, "+"] as const) {
      const joinedText = separator === undefined ? "L0Live" : "L0+Live";
      for (const mode of ["tracked-changes", "direct"] as const) {
        for (const [second, expected] of [
          [
            {
              id: "i1",
              type: "insertAfterBlock" as const,
              blockId: afterTarget,
              text: "new",
            },
            [joinedText, "new"],
          ],
          [
            {
              id: "i1",
              type: "insertBeforeBlock" as const,
              blockId: "1000000C",
              text: "new",
            },
            ["new", joinedText],
          ],
          [
            {
              id: "t1",
              type: "insertTable" as const,
              blockId: afterTarget,
              position: "after" as const,
              rows: [["Cell"]],
            },
            [joinedText, "Cell", ""],
          ],
        ] as const) {
          const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
            author: "Reviewer",
          });
          const res = rev.applyDocumentOperations(
            {
              version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
              mode,
              operations: [
                {
                  id: "m1",
                  type: "mergeBlockWithNext",
                  blockId: "10000000",
                  ...(separator === undefined ? {} : { separator }),
                },
                second,
              ],
            },
            { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
          );
          expect(res.applied.map(({ id }) => id)).toEqual(["m1", second.id]);
          expect(res.skipped).toEqual([]);
          rev.acceptAll();
          expect(rev.getContent().map(({ text }) => text)).toEqual([
            ...expected,
          ]);
        }
      }
    }
  }
});

test("Case 2: [E(kept), D, L] batch merge(E, '+') + tableAfter(D) keeps '+' out of the table cell and matches one at a time", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "1000000E", content: [] },
          {
            type: "paragraph",
            paraId: "1000000D",
            pPrMark: delMark(2),
            content: [
              {
                type: "deletion",
                info: { id: 3, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "1000000C",
            content: [textRun("Live")],
          },
        ],
      },
    },
  });
  for (const mode of ["tracked-changes", "direct"] as const) {
    const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
    });
    const res = rev.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "m1",
            type: "mergeBlockWithNext",
            blockId: "1000000E",
            separator: "+",
          },
          {
            id: "t1",
            type: "insertTable",
            blockId: "1000000D",
            position: "after",
            rows: [["Cell"]],
          },
        ],
      },
      { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
    );
    expect(res.applied.map(({ id }) => id)).toEqual(["m1", "t1"]);
    expect(res.skipped).toEqual([]);
    rev.acceptAll();
    expect(rev.getContent().map(({ text }) => text)).toEqual([
      "+Live",
      "Cell",
      "",
    ]);
  }
});

test("[E, w(delWords, kept), L] batch merge(w, '+') + tableAfter(E) honestly refuses the table as removedContent", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          {
            type: "paragraph",
            paraId: "1000000E",
            pPrMark: delMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "10000002",
            content: [
              {
                type: "deletion",
                info: { id: 2, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "1000000C",
            content: [textRun("Live")],
          },
        ],
      },
    },
  });
  for (const mode of ["tracked-changes", "direct"] as const) {
    const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
      author: "Reviewer",
    });
    const res = rev.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "m1",
            type: "mergeBlockWithNext",
            blockId: "10000002",
            separator: "+",
          },
          {
            id: "t1",
            type: "insertTable",
            blockId: "1000000E",
            position: "after",
            rows: [["Cell"]],
          },
        ],
      },
      { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
    );
    expect(res.applied.map(({ id }) => id)).toEqual(["m1"]);
    expect(res.skipped.map(({ id, reason }) => ({ id, reason }))).toEqual([
      { id: "t1", reason: "removedContent" },
    ]);
    rev.acceptAll();
    expect(rev.getContent().map(({ text }) => text)).toEqual(["+Live"]);
  }
});

test("[L00, L0(empty), E, D, L] two-merge chain sees L00 across L0 for text and table after E", async () => {
  const bytes = await createDocx({
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "10000001", content: [textRun("L00")] },
          { type: "paragraph", paraId: "10000002", content: [] },
          {
            type: "paragraph",
            paraId: "1000000E",
            pPrMark: delMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "1000000D",
            pPrMark: delMark(2),
            content: [
              {
                type: "deletion",
                info: { id: 3, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          {
            type: "paragraph",
            paraId: "1000000C",
            content: [textRun("Live")],
          },
        ],
      },
    },
  });
  for (const mode of ["tracked-changes", "direct"] as const) {
    for (const [third, expected] of [
      [
        {
          id: "i1",
          type: "insertAfterBlock" as const,
          blockId: "1000000E",
          text: "new",
        },
        ["L00Live", "new"],
      ],
      [
        {
          id: "t1",
          type: "insertTable" as const,
          blockId: "1000000E",
          position: "after" as const,
          rows: [["Cell"]],
        },
        ["L00Live", "Cell", ""],
      ],
    ] as const) {
      const rev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
      });
      const res = rev.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: [
            { id: "m1", type: "mergeBlockWithNext", blockId: "10000001" },
            { id: "m2", type: "mergeBlockWithNext", blockId: "10000002" },
            third,
          ],
        },
        { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
      );
      expect(res.applied.map(({ id }) => id)).toEqual(["m1", "m2", third.id]);
      expect(res.skipped).toEqual([]);
      rev.acceptAll();
      expect(rev.getContent().map(({ text }) => text)).toEqual([...expected]);
    }
  }
});

// When the insertion after E is listed BEFORE the merge(s) of L0/L00, D parts
// the gap so the new block stands right after E, and the later merge meets
// that new block — matching one at a time across all 8 combinations.
test("insert-before-merge on [L0, E, D, L3] and [L00, L0(empty), E, D, L3] matches one at a time", async () => {
  const bytesSingle = await createDocx({
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "10000000", content: [textRun("L0")] },
          {
            type: "paragraph",
            paraId: "1000000E",
            pPrMark: delMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "1000000D",
            pPrMark: delMark(2),
            content: [
              {
                type: "deletion",
                info: { id: 3, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          { type: "paragraph", paraId: "10000003", content: [textRun("L3")] },
        ],
      },
    },
  });
  const bytesChain = await createDocx({
    package: {
      document: {
        content: [
          { type: "paragraph", paraId: "10000001", content: [textRun("L00")] },
          { type: "paragraph", paraId: "10000002", content: [] },
          {
            type: "paragraph",
            paraId: "1000000E",
            pPrMark: delMark(1),
            content: [],
          },
          {
            type: "paragraph",
            paraId: "1000000D",
            pPrMark: delMark(2),
            content: [
              {
                type: "deletion",
                info: { id: 3, author: "Reviewer" },
                content: [textRun("Deleted")],
              },
            ],
          },
          { type: "paragraph", paraId: "10000003", content: [textRun("L3")] },
        ],
      },
    },
  });

  const cases = [
    {
      bytes: bytesSingle,
      ops: [
        {
          id: "t1",
          type: "insertTable" as const,
          blockId: "1000000E",
          position: "after" as const,
          rows: [["n0"]],
        },
        { id: "m1", type: "mergeBlockWithNext" as const, blockId: "10000000" },
      ],
    },
    {
      bytes: bytesSingle,
      ops: [
        {
          id: "i1",
          type: "insertAfterBlock" as const,
          blockId: "1000000E",
          text: "n0",
        },
        { id: "m1", type: "mergeBlockWithNext" as const, blockId: "10000000" },
      ],
    },
    {
      bytes: bytesChain,
      ops: [
        {
          id: "t1",
          type: "insertTable" as const,
          blockId: "1000000E",
          position: "after" as const,
          rows: [["n0"]],
        },
        { id: "m1", type: "mergeBlockWithNext" as const, blockId: "10000001" },
        { id: "m2", type: "mergeBlockWithNext" as const, blockId: "10000002" },
      ],
    },
    {
      bytes: bytesChain,
      ops: [
        {
          id: "i1",
          type: "insertAfterBlock" as const,
          blockId: "1000000E",
          text: "n0",
        },
        { id: "m1", type: "mergeBlockWithNext" as const, blockId: "10000001" },
        { id: "m2", type: "mergeBlockWithNext" as const, blockId: "10000002" },
      ],
    },
  ];

  for (const { bytes, ops } of cases) {
    for (const mode of ["direct", "tracked-changes"] as const) {
      const batchRev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
      });
      const batchRes = batchRev.applyDocumentOperations(
        {
          version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
          mode,
          operations: ops,
        },
        { snapshot: batchRev.snapshot(), undefinedReferences: "refuse" },
      );

      const seqRev = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        author: "Reviewer",
      });
      const seqApplied: string[] = [];
      const seqSkipped: string[] = [];
      for (const op of ops) {
        const r = seqRev.applyDocumentOperations(
          {
            version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
            mode,
            operations: [op],
          },
          { snapshot: seqRev.snapshot(), undefinedReferences: "refuse" },
        );
        seqApplied.push(...r.applied.map(({ id }) => id));
        seqSkipped.push(
          ...r.skipped.map(({ id, reason }) => `${id}:${reason}`),
        );
      }

      expect(batchRes.applied.map(({ id }) => id)).toEqual(seqApplied);
      expect(
        batchRes.skipped.map(({ id, reason }) => `${id}:${reason}`),
      ).toEqual(seqSkipped);
      batchRev.acceptAll();
      seqRev.acceptAll();
      expect(batchRev.getContent().map(({ text }) => text)).toEqual(
        seqRev.getContent().map(({ text }) => text),
      );
    }
  }
});
