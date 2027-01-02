import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";

import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { BlockContent, Document, Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import { hashFolioAIBlockText } from "./snapshot";

const open = (buf: ArrayBuffer) =>
  FolioDocxReviewer.fromBuffer(buf.slice(0), {
    author: "Reviewer",
    session: "canonical",
  });

const apply = (
  rev: FolioDocxReviewer,
  operations: Parameters<
    FolioDocxReviewer["applyDocumentOperations"]
  >[0]["operations"],
  mode: "direct" | "tracked-changes" | "suggested",
) =>
  rev.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, operations, mode },
    { snapshot: rev.snapshot(), undefinedReferences: "refuse" },
  );

const blockSummary = (rev: FolioDocxReviewer) =>
  rev.snapshot().blocks.map(({ id, kind, displayLabel, text }) => ({
    id,
    kind,
    displayLabel,
    text,
  }));

const ANCHOR_TYPES: ReadonlySet<string> = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentRangeStart",
  "commentRangeEnd",
  "commentReference",
]);

/** Every bookmark boundary and comment anchor, in order, with its identity. */
const anchorsIn = (value: unknown): string[] => {
  if (Array.isArray(value)) return value.flatMap(anchorsIn);
  if (typeof value !== "object" || value === null) return [];
  const type: unknown = Reflect.get(value, "type");
  if (typeof type === "string" && ANCHOR_TYPES.has(type))
    return [
      [type, Reflect.get(value, "id"), Reflect.get(value, "name")].join(" "),
    ];
  return Object.values(value).flatMap(anchorsIn);
};

/** The anchors each saved paragraph holds. */
const savedAnchors = (rev: FolioDocxReviewer) =>
  rev.toDocument().package.document.content.map(anchorsIn);

const commentSummary = (rev: FolioDocxReviewer) =>
  rev.getComments().map(({ id, author, text, anchoredText, blockId }) => ({
    id,
    author,
    text,
    anchoredText,
    blockId,
  }));

describe("tracked deletion of the final paragraph after an emptied predecessor", () => {
  const verifyCase = async (
    prevPara: Paragraph,
    expectedKind: "paragraph" | "listItem",
    comments?: Document["package"]["document"]["comments"],
  ) => {
    const doc: Document = {
      package: {
        readerCaptures: {},
        document: {
          content: [
            prevPara,
            {
              type: "paragraph",
              paraId: "00000002",
              content: [
                { type: "run", content: [{ type: "text", text: "Closing." }] },
              ],
            },
          ],
          finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
          ...(comments === undefined ? {} : { comments }),
        },
        numbering: {
          abstractNums: [
            {
              abstractNumId: 1,
              levels: [
                { ilvl: 0, numFmt: "decimal", lvlText: "%1.", start: 1 },
              ],
            },
            {
              abstractNumId: 2,
              levels: [{ ilvl: 0, numFmt: "bullet", lvlText: "•", start: 1 }],
            },
          ],
          nums: [
            { numId: 1, abstractNumId: 1 },
            { numId: 2, abstractNumId: 2 },
          ],
        },
        styles: {
          styles: [
            {
              styleId: "Heading1",
              name: "heading 1",
              type: "paragraph",
              pPr: { outlineLevel: { kind: "heading", level: 0 } },
            },
          ],
        },
      },
      warnings: [],
    };
    const buf = await createDocx(doc);

    const run = async (mode: "direct" | "tracked-changes", reject = false) => {
      const rev = await open(buf);
      const original = {
        blocks: blockSummary(rev),
        anchors: savedAnchors(rev),
        comments: commentSummary(rev),
      };
      const b0 = rev.snapshot().blocks[0];
      if (b0 === undefined) throw new Error("Expected first block.");
      expect(
        apply(
          rev,
          [
            {
              id: "op1",
              type: "replaceRange",
              range: {
                type: "textRange",
                story: "main",
                blockId: b0.id,
                startOffset: 0,
                endOffset: b0.text.length,
                selectedTextHash: hashFolioAIBlockText(b0.text),
              },
              replace: "",
            },
          ],
          mode,
        ).skipped,
      ).toEqual([]);
      expect(
        apply(
          rev,
          [{ id: "op2", type: "deleteBlock", blockId: "00000002" }],
          mode,
        ).skipped,
      ).toEqual([]);
      if (mode === "tracked-changes") {
        if (reject) rev.rejectAll();
        else rev.acceptAll();
      }
      return {
        original,
        blocks: blockSummary(rev),
        anchors: savedAnchors(rev),
        comments: commentSummary(rev),
      };
    };

    const direct = await run("direct");
    const accepted = await run("tracked-changes", false);
    const rejected = await run("tracked-changes", true);

    expect(accepted.blocks).toEqual(direct.blocks);
    expect(accepted.blocks[0]?.kind).toBe(expectedKind);
    expect(accepted.anchors).toEqual(direct.anchors);
    expect(accepted.anchors.flat()).toEqual(accepted.original.anchors.flat());
    expect(accepted.comments).toEqual(direct.comments);
    expect(accepted.comments.map(({ id }) => id)).toEqual(
      accepted.original.comments.map(({ id }) => id),
    );
    const { original, ...restored } = rejected;
    expect(restored).toEqual(original);
  };

  test("numbered item emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
        },
        content: [
          { type: "run", content: [{ type: "text", text: "Numbered item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("bullet item emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "run", content: [{ type: "text", text: "Bullet item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("heading emptied before final plain paragraph matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: { styleId: "Heading1" },
        content: [{ type: "run", content: [{ type: "text", text: "Title" }] }],
      },
      "paragraph",
    );
  });

  test("emptied bullet with a kept bookmark matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "bookmarkStart", id: 1, name: "bm" },
          { type: "bookmarkEnd", id: 1 },
          { type: "run", content: [{ type: "text", text: "Item" }] },
        ],
      },
      "paragraph",
    );
  });

  test("emptied bullet with a kept point comment matches direct mode and rejects cleanly", async () => {
    await verifyCase(
      {
        type: "paragraph",
        paraId: "00000001",
        formatting: {
          numPr: paragraphNumberingReference({ numId: 2, ilvl: 0 }),
        },
        content: [
          { type: "commentRangeStart", id: 5 },
          { type: "commentRangeEnd", id: 5 },
          { type: "commentReference", id: 5 },
          { type: "run", content: [{ type: "text", text: "Item" }] },
        ],
      },
      "listItem",
      [
        {
          id: 5,
          author: "A",
          anchorKind: "point",
          content: [
            {
              type: "paragraph",
              paraId: "00000005",
              content: [
                { type: "run", content: [{ type: "text", text: "Note" }] },
              ],
            },
          ],
        },
      ],
    );
  });
});

const other = (id: number) => ({
  id,
  author: "Other",
  date: "2026-01-02T03:04:05Z",
});
const numbered = {
  numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
};
const emptyLink = {
  type: "hyperlink",
  rId: "rId9",
  href: "https://example.org",
  children: [],
} as const satisfies Paragraph["content"][number];
const textRun = (text: string) =>
  ({
    type: "run",
    content: [{ type: "text", text }],
  }) as const satisfies Paragraph["content"][number];

/** A paragraph keeping no words once accepted, by what its review still holds. */
const PREDECESSORS = {
  blank: () => ({ content: [] }),
  "emptied by another author": (n) => ({
    content: [
      { type: "deletion", info: other(50 + n), content: [textRun("Item")] },
    ],
  }),
  "emptied by the same author": (n) => ({
    content: [
      {
        type: "deletion",
        info: { ...other(50 + n), author: "Reviewer" },
        content: [textRun("Item")],
      },
    ],
  }),
  "blank and joining on": (n) => ({
    content: [],
    pPrMark: { kind: "del", info: other(70 + n) },
  }),
  "emptied and joining on": (n) => ({
    content: [
      { type: "deletion", info: other(50 + n), content: [textRun("Item")] },
    ],
    pPrMark: { kind: "del", info: other(70 + n) },
  }),
} as const satisfies Record<
  string,
  (n: number) => Pick<Paragraph, "content" | "pPrMark">
>;
const predecessorNames = Object.keys(
  PREDECESSORS,
) as (keyof typeof PREDECESSORS)[];

const FINALS = {
  words: [textRun("Closing.")],
  "only an empty link": [emptyLink],
  "only an empty wrapper": [
    {
      type: "inlineWrapper",
      kind: "bidi",
      control: "embedding",
      content: [],
    },
  ],
} as const satisfies Record<string, Paragraph["content"]>;

const CONTAINERS = {
  body: (blocks) => blocks,
  cell: (blocks) => [
    {
      type: "table",
      columnWidths: [2400],
      rows: [
        { type: "tableRow", cells: [{ type: "tableCell", content: blocks }] },
      ],
    },
    { type: "paragraph", paraId: "00000010", content: [textRun("After.")] },
  ],
} as const satisfies Record<
  string,
  (blocks: Paragraph[]) => readonly BlockContent[]
>;

const LAST = "00000009";

/**
 * An applied tracked or suggested deletion of the last paragraph shows a
 * change and is recorded; a refused one changes nothing. Rejecting gives the
 * document back, and accepting gives the direct deletion's, whether that runs
 * before the other pending changes are accepted or after.
 */
const finalDeletionLaws = async (content: BlockContent[]) => {
  const buf = await createDocx({
    package: {
      document: {
        content,
        finalSectionProperties: { pageWidth: 12240, pageHeight: 15840 },
      },
      numbering: {
        abstractNums: [
          {
            abstractNumId: 1,
            levels: [{ ilvl: 0, numFmt: "decimal", lvlText: "%1." }],
          },
        ],
        nums: [{ numId: 1, abstractNumId: 1 }],
      },
    },
    warnings: [],
  });
  const deleteLast = (
    rev: FolioDocxReviewer,
    mode: Parameters<typeof apply>[2],
  ) => apply(rev, [{ id: "op", type: "deleteBlock", blockId: LAST }], mode);
  const reads = (rev: FolioDocxReviewer) => ({
    text: rev.getContentAsText({ annotated: true }),
    blocks: blockSummary(rev),
    changes: rev
      .getChanges()
      .map(({ type, text, author }) => ({ type, text, author })),
  });
  const shape = (rev: FolioDocxReviewer) =>
    blockSummary(rev).map(({ id: _id, ...block }) => block);

  const directFirst = await open(buf);
  deleteLast(directFirst, "direct");
  directFirst.acceptAll();
  const acceptedFirst = await open(buf);
  acceptedFirst.acceptAll();
  deleteLast(acceptedFirst, "direct");
  const promised = [shape(directFirst), shape(acceptedFirst)];

  const outcomes = new Set<string>();
  for (const mode of ["tracked-changes", "suggested"] as const) {
    const rev = await open(buf);
    const before = reads(rev);
    const { applied, skipped } = deleteLast(rev, mode);
    if (applied.length === 0) {
      expect(skipped).toHaveLength(1);
      expect(reads(rev)).toEqual(before);
      outcomes.add(skipped[0]?.reason ?? "unreported");
      continue;
    }
    outcomes.add("applied");
    expect(reads(rev)).not.toEqual(before);

    const rejected = await open(buf);
    deleteLast(rejected, mode);
    if (mode === "suggested") {
      expect(rejected.rejectSuggestion("op")).toBe(true);
      expect(reads(rejected)).toEqual(before);
      expect(rejected.toDocument().package.document.content).toEqual(
        (await open(buf)).toDocument().package.document.content,
      );
      expect(rev.acceptSuggestion("op")).toBe(true);
    } else {
      rejected.rejectAll();
      const untouched = await open(buf);
      untouched.rejectAll();
      expect(rejected.toDocument().package.document.content).toEqual(
        untouched.toDocument().package.document.content,
      );
    }
    rev.acceptAll();
    expect(promised).toContainEqual(shape(rev));
    expect(rev.getChanges()).toEqual([]);
  }
  // A suggestion stages only what tracking admits, and the reverse.
  expect(outcomes.size).toBe(1);
  return [...outcomes];
};

const single = predecessorNames.map((name) => [name]);
const pairs = predecessorNames.flatMap((first) =>
  predecessorNames.map((second) => [first, second]),
);
const CHAINS = {
  body: [...single, ...pairs],
  cell: single,
} as const satisfies Record<
  keyof typeof CONTAINERS,
  (keyof typeof PREDECESSORS)[][]
>;
const MATRIX_TIMEOUT_MS = 60_000;

describe.each(Object.keys(CONTAINERS) as (keyof typeof CONTAINERS)[])(
  "deleting the last paragraph of a %s after paragraphs that keep no words",
  (container) => {
    test.each(Object.keys(FINALS) as (keyof typeof FINALS)[])(
      "holding %s is recorded and resolves as promised, or is refused",
      async (held) => {
        const outcomes = new Map<string, string[]>();
        for (const chain of CHAINS[container]) {
          const paragraphs: Paragraph[] = chain.map((name, index) => ({
            type: "paragraph",
            paraId: `0000000${index + 1}`,
            formatting: numbered,
            ...PREDECESSORS[name](index + 1),
          }));
          paragraphs.push({
            type: "paragraph",
            paraId: LAST,
            content: [...FINALS[held]],
          });
          outcomes.set(
            chain.join(" + "),
            await finalDeletionLaws([...CONTAINERS[container](paragraphs)]),
          );
        }
        // Words are always deleted. Without any, the break before the last
        // paragraph is the change: none is left where every break is taken.
        for (const [chain, outcome] of outcomes)
          expect({ chain, outcome }).toEqual({
            chain,
            outcome:
              held === "words" ||
              chain.split(" + ").some((name) => !name.endsWith("joining on"))
                ? ["applied"]
                : ["noopOperation"],
          });
      },
      MATRIX_TIMEOUT_MS,
    );
  },
);
