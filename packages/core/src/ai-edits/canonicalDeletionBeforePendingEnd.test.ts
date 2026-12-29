import { afterAll, beforeAll, expect, setSystemTime, test } from "bun:test";

import { paragraphsDocx, textRun } from "../__tests__/operationBatchDocuments";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { FolioDocxReviewer } from "./headless";

beforeAll(() => setSystemTime(new Date("2026-01-01T12:00:00Z")));
afterAll(() => setSystemTime());

const MODES = ["suggested", "tracked-changes"] as const;
type Mode = (typeof MODES)[number];

const apply = (
  reviewer: FolioDocxReviewer,
  mode: Mode | "direct",
  operations: readonly FolioDocumentOperation[],
) => {
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations: [...operations],
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  expect(skipped).toEqual([]);
};

/** Four paragraphs, the last one's deletion pending, and their ids. */
const openWithPendingEnd = async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await paragraphsDocx(
      ["Title", "Alpha", "Bravo", "Charlie"].map((text) => [textRun(text)]),
    ),
    { session: "canonical" },
  );
  const ids = reviewer.getContent().map(({ id }) => id);
  apply(reviewer, "tracked-changes", [
    { id: "pending", type: "deleteBlock", blockId: ids[3] ?? "" },
  ]);
  return { reviewer, ids };
};

/** What a review shows while the changes pend, and what accepting them leaves. */
const outcome = (reviewer: FolioDocxReviewer) => {
  const shown = () =>
    reviewer
      .getContent()
      .map(({ kind, displayLabel, text }) => ({ kind, displayLabel, text }));
  const pending = shown();
  for (const id of new Set(
    reviewer.exportPendingSuggestions().map(({ suggestionId }) => suggestionId),
  ))
    expect(reviewer.acceptSuggestion(id)).toBe(true);
  reviewer.acceptAll();
  return { pending, accepted: shown() };
};

// The deletions leave only a paragraph a pending deletion takes after them:
// they retire the inserted paragraph's break, not the title's.
for (const mode of MODES)
  for (const numbered of [false, true])
    for (const order of [
      [0, 1, 2],
      [0, 2, 1],
      [1, 0, 2],
      [1, 2, 0],
      [2, 0, 1],
      [2, 1, 0],
    ])
      test(`${mode}: an insertion before deletions that reach a pending end, ${numbered ? "numbered" : "plain"}, in order ${order.join("")}`, async () => {
        const batch = await openWithPendingEnd();
        const alone = await openWithPendingEnd();
        const [title = "", first = "", second = ""] = batch.ids;
        const operations: readonly FolioDocumentOperation[] = [
          { id: "first", type: "deleteBlock", blockId: first },
          {
            id: "insert",
            type: "insertAfterBlock",
            blockId: title,
            text: "Payment.",
            ...(numbered && {
              numbering: { kind: "newList", format: "numbered" },
            }),
          },
          { id: "second", type: "deleteBlock", blockId: second },
        ];
        const ordered = order.flatMap((index) => operations[index] ?? []);
        apply(batch.reviewer, mode, ordered);
        for (const operation of ordered)
          apply(alone.reviewer, mode, [operation]);

        const result = outcome(batch.reviewer);
        expect(result.accepted.map(({ text }) => text)).toEqual([
          "Title",
          "Payment.",
        ]);
        // Once a deletion sent before it has retired the title's break, an
        // insertion sent last goes after that join: the batch reads the
        // title as it stood before.
        if (order[2] !== 1) expect(result).toEqual(outcome(alone.reviewer));
      });

for (const pendingCount of [1, 2]) {
  test(`deleting the last paragraph keeps an insertion separate across pending deletions (count ${pendingCount})`, async () => {
    const texts = [
      "Kept.",
      ...Array.from(
        { length: pendingCount },
        (_, index) => `Pending ${index}.`,
      ),
      "Last.",
    ];
    const bytes = await paragraphsDocx(texts.map((text) => [textRun(text)]));
    const readAccepted = async (mode: "direct" | "tracked-changes") => {
      const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0), {
        session: "canonical",
      });
      const ids = reviewer.getContent().map(({ id }) => id);
      const first = ids.at(0);
      const last = ids.at(-1);
      if (first === undefined || last === undefined)
        throw new Error("Missing paragraphs");
      for (const [index, blockId] of ids.slice(1, -1).entries())
        apply(reviewer, mode, [
          { id: `pending-${index}`, type: "deleteBlock", blockId },
        ]);
      apply(reviewer, mode, [
        {
          id: "insert",
          type: "insertAfterBlock",
          blockId: first,
          text: "Inserted.",
          styleId: "Heading2",
        },
        { id: "delete-last", type: "deleteBlock", blockId: last },
      ]);
      return outcome(reviewer).accepted;
    };
    const direct = await readAccepted("direct");
    expect(direct.map(({ text }) => text)).toEqual(["Kept.", "Inserted."]);
    expect(await readAccepted("tracked-changes")).toEqual(direct);
  });
}

// #4596, 10564e45bb7a5cfe. Deleting B hands A's break to B. The
// paragraphs requested after A still share one gap in request order.
for (const words of [
  ["Goods", "Schedule"],
  ["C", "B", "A"],
])
  for (let at = 0; at <= words.length; at++) {
    const deletionIndex = at;
    test(`suggestions after A keep ${words.join(", ")} with final deletion at ${at}`, async () => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        await paragraphsDocx([[textRun("A")], [textRun("B")]]),
        { session: "canonical" },
      );
      const [first, last] = reviewer.getContent();
      const operations: FolioDocumentOperation[] = words.map((text, index) => ({
        id: "add-" + index,
        type: "insertAfterBlock",
        blockId: first?.id ?? "",
        text,
      }));
      operations.splice(deletionIndex, 0, {
        id: "remove",
        type: "deleteBlock",
        blockId: last?.id ?? "",
      });
      apply(reviewer, "suggested", operations);
      const { pending, accepted } = outcome(reviewer);
      expect(accepted.map(({ text }) => text)).toEqual(["A", ...words]);
      expect(pending.map(({ text }) => text).filter(Boolean)).toEqual([
        "A",
        ...words,
      ]);
    });
  }

// Request order in both listings, direct mode parity, and save/reopen/rejectAll restoration.
for (const [firstWord, secondWord] of [
  ["First", "Second"],
  ["Second", "First"],
] as const) {
  test(`closing deletion keeps request order (${firstWord}, ${secondWord}), matches direct, and restores on rejectAll`, async () => {
    const sourceBytes = await paragraphsDocx([[textRun("A")], [textRun("B")]]);
    const runMode = async (
      mode: "direct" | "tracked-changes" | "suggested",
    ) => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        sourceBytes.slice(0),
        {
          session: "canonical",
        },
      );
      const [first, last] = reviewer.getContent();
      apply(reviewer, mode, [
        { id: "remove", type: "deleteBlock", blockId: last?.id ?? "" },
        {
          id: "add-0",
          type: "insertAfterBlock",
          blockId: first?.id ?? "",
          text: firstWord,
        },
        {
          id: "add-1",
          type: "insertAfterBlock",
          blockId: first?.id ?? "",
          text: secondWord,
        },
      ]);
      return reviewer;
    };

    const direct = await runMode("direct");
    const directTexts = direct.getContent().map(({ text }) => text);
    expect(directTexts).toEqual(["A", firstWord, secondWord]);

    const suggested = await runMode("suggested");
    expect(outcome(suggested).accepted.map(({ text }) => text)).toEqual(
      directTexts,
    );

    const tracked = await runMode("tracked-changes");
    const reopenedForReject = await FolioDocxReviewer.fromBuffer(
      await tracked.toBuffer(),
      { session: "canonical" },
    );
    reopenedForReject.rejectAll();
    expect(reopenedForReject.getContent().map(({ text }) => text)).toEqual([
      "A",
      "B",
    ]);
  });
}

// When another insertion group stretches the replay window over the closing
// deletion, the deletion is admitted in the same window ahead of the x/y group
// and not yet in appliedById when the group anchor is chosen.
for (const [label, order] of [
  ["[D C, x, y, m, n]", ["delC", "x", "y", "m", "n"]],
  ["[D C, x, y, n, m]", ["delC", "x", "y", "n", "m"]],
  ["[D C, m, n, x, y]", ["delC", "m", "n", "x", "y"]],
  ["[D C, x, m, n, y]", ["delC", "x", "m", "n", "y"]],
] as const) {
  test(`closing deletion inside a wider replay window keeps request order ${label}`, async () => {
    const sourceBytes = await paragraphsDocx([
      [textRun("A")],
      [textRun("B")],
      [textRun("C")],
    ]);
    const runMode = async (mode: "direct" | "suggested") => {
      const reviewer = await FolioDocxReviewer.fromBuffer(
        sourceBytes.slice(0),
        {
          session: "canonical",
        },
      );
      const [a, b, c] = reviewer.getContent();
      const byKey: Record<string, FolioDocumentOperation> = {
        delC: { id: "del-c", type: "deleteBlock", blockId: c?.id ?? "" },
        x: {
          id: "x",
          type: "insertAfterBlock",
          blockId: b?.id ?? "",
          text: "x",
        },
        y: {
          id: "y",
          type: "insertAfterBlock",
          blockId: b?.id ?? "",
          text: "y",
        },
        m: {
          id: "m",
          type: "insertBeforeBlock",
          blockId: b?.id ?? "",
          text: "m",
        },
        n: {
          id: "n",
          type: "insertAfterBlock",
          blockId: a?.id ?? "",
          text: "n",
        },
      };
      apply(
        reviewer,
        mode,
        order.map((key) => byKey[key]!),
      );
      return reviewer;
    };

    const direct = await runMode("direct");
    const directTexts = direct.getContent().map(({ text }) => text);

    const suggested = await runMode("suggested");
    expect(outcome(suggested).accepted.map(({ text }) => text)).toEqual(
      directTexts,
    );

    const forReject = await runMode("suggested");
    forReject.rejectAll();
    expect(forReject.getContent().map(({ text }) => text)).toEqual([
      "A",
      "B",
      "C",
    ]);
  });
}

// Mixed insertAfter(A) and insertBefore(B) beside a closing deletion of B:
// the suggested result matches direct once accepted.
test("insertAfter(A) and insertBefore(B) beside a closing deletion match direct", async () => {
  const sourceBytes = await paragraphsDocx([[textRun("A")], [textRun("B")]]);
  const runMode = async (mode: "direct" | "suggested") => {
    const reviewer = await FolioDocxReviewer.fromBuffer(sourceBytes.slice(0), {
      session: "canonical",
    });
    const [first, last] = reviewer.getContent();
    apply(reviewer, mode, [
      { id: "remove", type: "deleteBlock", blockId: last?.id ?? "" },
      {
        id: "after-a",
        type: "insertAfterBlock",
        blockId: first?.id ?? "",
        text: "AfterA",
      },
      {
        id: "before-b",
        type: "insertBeforeBlock",
        blockId: last?.id ?? "",
        text: "BeforeB",
      },
    ]);
    return mode === "direct"
      ? reviewer.getContent().map(({ text }) => text)
      : outcome(reviewer).accepted.map(({ text }) => text);
  };
  expect(await runMode("suggested")).toEqual(await runMode("direct"));
});
