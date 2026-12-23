import { describe, expect, spyOn, test } from "bun:test";

import type { BlockContent, Document, Paragraph } from "../../model/document";
import { applyDocumentOps } from "../apply";
import * as blocks from "../blocks";
import {
  adjacentEditorParagraphGroups,
  compileEditorIntent,
  type EditorIntent,
  type EditorIntentMode,
  editorParagraphGroupAt,
  editorParagraphGroups,
  OP_STORIES,
} from "../documentOps";
import { allocateEditorIntentIds } from "../editorIntent";
import { packageParagraphIdIndex } from "../ids";

const makePara = (index: number, text: string): Paragraph => ({
  type: "paragraph",
  paraId: (0x10000001 + index).toString(16).toUpperCase(),
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const makeDoc = (content: BlockContent[]): Document => ({
  package: {
    document: { content },
  },
});

const makeMode = (
  doc: Document,
  intent: EditorIntent,
  tracked: boolean,
): EditorIntentMode => {
  if (!tracked) return { type: "editing" };
  const allocation = allocateEditorIntentIds(doc, intent).unwrap();
  return {
    type: "suggesting",
    revision: {
      id: allocation.revisionId,
      author: "A",
      date: "2026-12-19T00:00:00Z",
    },
    newIds: allocation.newIds,
  };
};

describe("Part A tail-scan bounds (groups & paragraph IDs)", () => {
  test("editorParagraphGroupAt and adjacentEditorParagraphGroups match full scan on every paragraph including deleted-mark chains", () => {
    const p0 = makePara(0, "Alpha");
    const p1: Paragraph = {
      ...makePara(1, "Joined-1"),
      pPrMark: { kind: "del", info: { id: 1, author: "A" } },
    };
    const p2 = makePara(2, "Joined-2");
    const p3 = makePara(3, "After");
    const doc = makeDoc([p0, p1, p2, p3]);

    const full = editorParagraphGroups(doc, OP_STORIES.MAIN);
    expect(full.map((g) => g.text)).toEqual([
      "Alpha",
      "Joined-1Joined-2",
      "After",
    ]);

    for (const para of [p0, p1, p2, p3]) {
      const id = para.paraId!;
      const expected = full.find((g) =>
        g.paragraphs.some((p) => p.paraId === id),
      );
      expect(editorParagraphGroupAt(doc, OP_STORIES.MAIN, id)).toMatchObject({
        blockId: expected?.blockId,
        text: expected?.text,
      });

      const idx = full.findIndex((g) =>
        g.paragraphs.some((p) => p.paraId === id),
      );
      const back = adjacentEditorParagraphGroups(
        doc,
        OP_STORIES.MAIN,
        id,
        "backward",
      );
      if (idx <= 0) expect(back).toBeUndefined();
      else {
        expect(back?.first.blockId).toBe(full[idx - 1]?.blockId);
        expect(back?.second.blockId).toBe(full[idx]?.blockId);
      }

      const fwd = adjacentEditorParagraphGroups(
        doc,
        OP_STORIES.MAIN,
        id,
        "forward",
      );
      if (idx < 0 || idx >= full.length - 1) expect(fwd).toBeUndefined();
      else {
        expect(fwd?.first.blockId).toBe(full[idx]?.blockId);
        expect(fwd?.second.blockId).toBe(full[idx + 1]?.blockId);
      }
    }
  });

  test("Enter split and Backspace join in a 200-paragraph document stay local in both editing and suggesting modes", () => {
    for (const tracked of [false, true]) {
      const paragraphs = Array.from({ length: 200 }, (_, i) =>
        makePara(i, `Clause ${i + 1} body text`),
      );
      const doc = makeDoc(paragraphs);
      // Warm the persistent locator and paragraph-id index once (as session open does).
      const midId = paragraphs[100]!.paraId!;
      expect(editorParagraphGroupAt(doc, OP_STORIES.MAIN, midId)).toBeDefined();
      packageParagraphIdIndex(doc.package);

      const splitIntent: EditorIntent = {
        type: "splitParagraph",
        at: { story: OP_STORIES.MAIN, blockId: midId, offset: 6 },
        newBlockId: "20000001",
      };
      const splitMode = makeMode(doc, splitIntent, tracked);

      let fullStoryWalks = 0;
      const origStoryParagraphs = blocks.storyParagraphs;
      const storyWalks = spyOn(blocks, "storyParagraphs").mockImplementation(
        (body) => {
          if (body.content.length > 2) fullStoryWalks += 1;
          return origStoryParagraphs(body);
        },
      );
      try {
        const split = compileEditorIntent(doc, {
          intent: splitIntent,
          mode: splitMode,
        });
        expect(split.isOk()).toBe(true);
        if (!split.isOk()) return;

        const afterSplit = applyDocumentOps(doc, split.value.ops);
        expect(afterSplit.isOk()).toBe(true);
        if (!afterSplit.isOk()) return;
        const splitDoc = afterSplit.value.document;
        packageParagraphIdIndex(splitDoc.package);

        const adjacent = adjacentEditorParagraphGroups(
          splitDoc,
          OP_STORIES.MAIN,
          midId,
          "forward",
        );
        expect(adjacent).toBeDefined();
        const nextId = adjacent!.second.paragraphs[0]!.paraId!;

        const joinIntent: EditorIntent = {
          type: "joinParagraphs",
          story: OP_STORIES.MAIN,
          blockId: midId,
          nextBlockId: nextId,
        };
        storyWalks.mockRestore();
        const joinMode = makeMode(splitDoc, joinIntent, tracked);
        const joinStoryWalks = spyOn(
          blocks,
          "storyParagraphs",
        ).mockImplementation((body) => {
          if (body.content.length > 2) fullStoryWalks += 1;
          return origStoryParagraphs(body);
        });
        try {
          const join = compileEditorIntent(splitDoc, {
            intent: joinIntent,
            mode: joinMode,
          });
          expect(join.isOk()).toBe(true);
          if (!join.isOk()) return;

          const afterJoin = applyDocumentOps(splitDoc, join.value.ops);
          expect(afterJoin.isOk()).toBe(true);
          // Bounded constant (0 group scans; at most 2 internal locator/note checks).
          expect(fullStoryWalks).toBeLessThanOrEqual(2);
        } finally {
          joinStoryWalks.mockRestore();
        }
      } finally {
        storyWalks.mockRestore();
      }
    }
  });

  test("bulk select-all list toggle over 2,000 paragraphs (after start+end inserts) and 500 text-box paragraphs stays linear", () => {
    // 1. 2,000 paragraphs, insert at start and end, then bulk setList across all.
    const paras = Array.from({ length: 2000 }, (_, i) =>
      makePara(i, `Clause ${i + 1}`),
    );
    let doc = makeDoc(paras);
    const startIntent: EditorIntent = {
      type: "splitParagraph",
      at: { story: OP_STORIES.MAIN, blockId: paras[0]!.paraId!, offset: 3 },
      newBlockId: "20000001",
    };
    const startSplit = compileEditorIntent(doc, {
      intent: startIntent,
      mode: makeMode(doc, startIntent, false),
    });
    expect(startSplit.isOk()).toBe(true);
    if (startSplit.isOk()) {
      const r = applyDocumentOps(doc, startSplit.value.ops);
      expect(r.isOk()).toBe(true);
      if (r.isOk()) doc = r.value.document;
    }
    const endIntent: EditorIntent = {
      type: "splitParagraph",
      at: {
        story: OP_STORIES.MAIN,
        blockId: paras[1999]!.paraId!,
        offset: 3,
      },
      newBlockId: "20000002",
    };
    const endSplit = compileEditorIntent(doc, {
      intent: endIntent,
      mode: makeMode(doc, endIntent, false),
    });
    expect(endSplit.isOk()).toBe(true);
    if (endSplit.isOk()) {
      const r = applyDocumentOps(doc, endSplit.value.ops);
      expect(r.isOk()).toBe(true);
      if (r.isOk()) doc = r.value.document;
    }

    const allIds = doc.package.document.content
      .filter((b): b is Paragraph => b.type === "paragraph")
      .map((p) => p.paraId!);

    const origStoryParagraphs = blocks.storyParagraphs;
    for (const [tracked, targetIds] of [
      [false, allIds],
      [true, allIds.slice(0, 150)],
    ] as const) {
      const bulkIntent: EditorIntent = {
        type: "setList",
        target: { type: "existing", numId: 1 },
        items: targetIds.map((blockId) => ({
          at: { story: OP_STORIES.MAIN, blockId, offset: 0 },
          ilvl: 0,
        })),
      };
      const bulkMode = makeMode(doc, bulkIntent, tracked);
      let bulkStoryWalks = 0;
      const walkSpy = spyOn(blocks, "storyParagraphs").mockImplementation(
        (body) => {
          if (body.content.length > 100) bulkStoryWalks += 1;
          return origStoryParagraphs(body);
        },
      );
      try {
        const bulk = compileEditorIntent(doc, {
          intent: bulkIntent,
          mode: bulkMode,
        });
        expect(bulk.isOk()).toBe(true);
        // One-pass map built on 2nd lookup -> O(N), not O(N^2)!
        expect(bulkStoryWalks).toBeLessThanOrEqual(4);
      } finally {
        walkSpy.mockRestore();
      }
    }

    // 2. 500 paragraphs in a text box inside a 2,000-paragraph host story.
    const boxParas = Array.from({ length: 500 }, (_, i) =>
      makePara(5000 + i, `Box ${i + 1}`),
    );
    const hostWithBox = makeDoc([
      {
        type: "paragraph",
        paraId: "30000001",
        content: [
          {
            type: "run",
            content: [
              {
                type: "shape",
                shape: {
                  type: "shape",
                  shapeType: "textBox",
                  id: "1",
                  size: { width: 2_000_000, height: 800_000 },
                  textBody: { content: boxParas },
                },
              },
            ],
          },
        ],
      },
      ...paras,
    ]);
    let boxStoryWalks = 0;
    const boxWalkSpy = spyOn(blocks, "storyParagraphs").mockImplementation(
      (body) => {
        if (body.content.length > 100) boxStoryWalks += 1;
        return origStoryParagraphs(body);
      },
    );
    try {
      const boxIntent: EditorIntent = {
        type: "setList",
        target: { type: "existing", numId: 1 },
        items: boxParas.map((p) => ({
          at: { story: OP_STORIES.MAIN, blockId: p.paraId!, offset: 0 },
          ilvl: 0,
        })),
      };
      const bulkBox = compileEditorIntent(hostWithBox, {
        intent: boxIntent,
        mode: makeMode(hostWithBox, boxIntent, false),
      });
      expect(bulkBox.isOk()).toBe(true);
      expect(boxStoryWalks).toBeLessThanOrEqual(4);
    } finally {
      boxWalkSpy.mockRestore();
    }
  });
});
