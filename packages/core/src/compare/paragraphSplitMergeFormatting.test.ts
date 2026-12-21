import { panic } from "better-result";
import { describe, expect, test } from "bun:test";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import { expectParagraphBlock } from "../../../../test/paragraphBlock";
import { FolioDocxReviewer } from "../ai-edits/headless";
import type { FolioAIParagraphSpacing } from "../ai-edits/types";
import { createDocx } from "../docx/rezip";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import type { Paragraph, ParagraphAlignment, Table } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "compare",
  timestamp: "2026-09-11T00:00:00.000Z",
} as const;

type DirectParagraphFormatting = {
  styleId: string;
  alignment: ParagraphAlignment;
  spacing: FolioAIParagraphSpacing;
};

const SESSIONS: readonly HeadlessReviewerSession[] = ["canonical"];

const JOINED_FORMATTING = {
  styleId: "JoinedBody",
  alignment: "left",
  spacing: { spaceBefore: 120, spaceAfter: 60 },
} as const satisfies DirectParagraphFormatting;

const FIRST_SPLIT_FORMATTING = {
  styleId: "OpeningBody",
  alignment: "center",
  spacing: { spaceBefore: 240, lineSpacing: 360, lineSpacingRule: "exact" },
} as const satisfies DirectParagraphFormatting;

const SECOND_SPLIT_FORMATTING = {
  styleId: "ClosingBody",
  alignment: "right",
  spacing: { spaceAfter: 360, afterAutospacing: true },
} as const satisfies DirectParagraphFormatting;

const JOINED_BLOCKS = [
  { paraId: "11111111", text: "Alpha Beta", formatting: JOINED_FORMATTING },
] as const;

const SPLIT_BLOCKS = [
  { paraId: "22222222", text: "Alpha", formatting: FIRST_SPLIT_FORMATTING },
  { paraId: "33333333", text: "Beta", formatting: SECOND_SPLIT_FORMATTING },
] as const;

const paragraph = (
  paraId: string,
  text: string,
  { styleId, alignment, spacing }: DirectParagraphFormatting,
): Paragraph => ({
  type: "paragraph",
  paraId,
  textId: paraId,
  formatting: { styleId, alignment, ...spacing },
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const documentWith = async (
  blocks: readonly {
    paraId: string;
    text: string;
    formatting: DirectParagraphFormatting;
  }[],
): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.styles = {
    styles: [
      { type: "paragraph", styleId: "Normal", name: "Normal", default: true },
      {
        type: "paragraph",
        styleId: JOINED_FORMATTING.styleId,
        name: "Joined Body",
      },
      {
        type: "paragraph",
        styleId: FIRST_SPLIT_FORMATTING.styleId,
        name: "Opening Body",
      },
      {
        type: "paragraph",
        styleId: SECOND_SPLIT_FORMATTING.styleId,
        name: "Closing Body",
      },
    ],
  };
  document.package.document.content = blocks.map(
    ({ paraId, text, formatting }) => paragraph(paraId, text, formatting),
  );
  return await createDocx(document);
};

const tableDocumentWith = async (
  blocks: readonly {
    paraId: string;
    text: string;
    formatting: DirectParagraphFormatting;
  }[],
): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.styles = {
    styles: [
      { type: "paragraph", styleId: "Normal", name: "Normal", default: true },
      {
        type: "paragraph",
        styleId: JOINED_FORMATTING.styleId,
        name: "Joined Body",
      },
      {
        type: "paragraph",
        styleId: FIRST_SPLIT_FORMATTING.styleId,
        name: "Opening Body",
      },
      {
        type: "paragraph",
        styleId: SECOND_SPLIT_FORMATTING.styleId,
        name: "Closing Body",
      },
    ],
  };
  const table: Table = {
    type: "table",
    rows: [
      {
        type: "tableRow",
        cells: [
          {
            type: "tableCell",
            content: blocks.map(({ paraId, text, formatting }) =>
              paragraph(paraId, text, formatting),
            ),
          },
        ],
      },
    ],
  };
  document.package.document.content = [
    table,
    { type: "paragraph", paraId: "44444444", textId: "44444444", content: [] },
  ];
  return await createDocx(document);
};

const joinedDocument = (): Promise<ArrayBuffer> => documentWith(JOINED_BLOCKS);

const splitDocument = (): Promise<ArrayBuffer> => documentWith(SPLIT_BLOCKS);

const projectedBlocks = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map((block) => {
    const paragraphBlock = expectParagraphBlock(block);
    return {
      text: paragraphBlock.text,
      styleId: paragraphBlock.styleId,
      directAlignment: paragraphBlock.directAlignment,
      directSpacing: paragraphBlock.directSpacing,
    };
  });

const JOINED_PROJECTION = [
  {
    text: "Alpha Beta",
    styleId: JOINED_FORMATTING.styleId,
    directAlignment: JOINED_FORMATTING.alignment,
    directSpacing: JOINED_FORMATTING.spacing,
  },
];

const SPLIT_PROJECTION = [
  {
    text: "Alpha",
    styleId: FIRST_SPLIT_FORMATTING.styleId,
    directAlignment: FIRST_SPLIT_FORMATTING.alignment,
    directSpacing: FIRST_SPLIT_FORMATTING.spacing,
  },
  {
    text: "Beta",
    styleId: SECOND_SPLIT_FORMATTING.styleId,
    directAlignment: SECOND_SPLIT_FORMATTING.alignment,
    directSpacing: SECOND_SPLIT_FORMATTING.spacing,
  },
];

const EMPTY_CARRIER_PROJECTION = {
  text: "",
  styleId: undefined,
  directAlignment: undefined,
  directSpacing: undefined,
};

const mainDocumentXml = async (buffer: ArrayBuffer): Promise<string> => {
  const part = (await ZipArchive.read(buffer)).entry("word/document.xml");
  if (!part) {
    return panic("expected word/document.xml");
  }
  return await part.text();
};

const expectReviewedProjection = async (
  buffer: ArrayBuffer,
  action: "accept" | "reject",
  expected: readonly ReturnType<typeof projectedBlocks>[number][],
): Promise<void> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
  const revisionCount = (
    action === "accept" ? reviewer.acceptAll() : reviewer.rejectAll()
  ).resolved;
  expect(revisionCount).toBeGreaterThan(0);
  expect(reviewer.getChanges()).toEqual([]);
  expect(projectedBlocks(reviewer)).toEqual(expected);

  const saved = await reviewer.toBuffer();
  const savedXml = await mainDocumentXml(saved);
  expect(savedXml).not.toContain("<w:pPrChange");
  expect(savedXml).not.toContain("<w:ins");
  expect(savedXml).not.toContain("<w:del");
  const reopened = await FolioDocxReviewer.fromBuffer(saved);
  expect(reopened.getChanges()).toEqual([]);
  expect(projectedBlocks(reopened)).toEqual(expected);
};

describe("paragraph split and merge formatting", () => {
  test("direct split and merge operations apply their complete paragraph property payloads", async () => {
    const splitting = await FolioDocxReviewer.fromBuffer(
      await joinedDocument(),
    );
    const joinedBlockId = splitting.snapshot().blocks.at(0)?.id;
    if (!joinedBlockId) {
      panic("expected a joined paragraph block id");
    }
    const split = splitting.applyDocumentOperations(
      {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "split",
            type: "splitBlock",
            blockId: joinedBlockId,
            offset: 5,
            separator: " ",
            firstParagraphProperties: {
              styleId: FIRST_SPLIT_FORMATTING.styleId,
              alignment: FIRST_SPLIT_FORMATTING.alignment,
              spacing: FIRST_SPLIT_FORMATTING.spacing,
            },
            secondParagraphProperties: {
              styleId: SECOND_SPLIT_FORMATTING.styleId,
              alignment: SECOND_SPLIT_FORMATTING.alignment,
              spacing: SECOND_SPLIT_FORMATTING.spacing,
            },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );
    expect(split.skipped).toEqual([]);
    expect(projectedBlocks(splitting)).toEqual(SPLIT_PROJECTION);

    const merging = await FolioDocxReviewer.fromBuffer(await splitDocument());
    const firstSplitBlockId = merging.snapshot().blocks.at(0)?.id;
    if (!firstSplitBlockId) {
      panic("expected a split paragraph block id");
    }
    const merge = merging.applyDocumentOperations(
      {
        version: 1,
        mode: "direct",
        operations: [
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId: firstSplitBlockId,
            separator: " ",
            mergedParagraphProperties: {
              styleId: JOINED_FORMATTING.styleId,
              alignment: JOINED_FORMATTING.alignment,
              spacing: JOINED_FORMATTING.spacing,
            },
          },
        ],
      },
      { snapshot: merging.snapshot(), undefinedReferences: "refuse" },
    );
    expect(merge.skipped).toEqual([]);
    expect(projectedBlocks(merging)).toEqual(JOINED_PROJECTION);
  });

  test("a split carries each resulting paragraph's style, alignment, and spacing", async () => {
    const result = await compareDocx(
      await joinedDocument(),
      await splitDocument(),
      OPTIONS,
    );
    if (result.isErr()) {
      throw result.error;
    }

    expect(result.value.verification).toEqual({ status: "verified" });
    expect(result.value.unsupported).toEqual([]);
    expect(result.value.changes).toEqual([
      expect.objectContaining({ kind: "split" }),
      expect.objectContaining({
        kind: "paragraph-format",
        targetBlockId: "22222222",
        properties: {
          styleId: FIRST_SPLIT_FORMATTING.styleId,
          alignment: FIRST_SPLIT_FORMATTING.alignment,
          spacing: FIRST_SPLIT_FORMATTING.spacing,
        },
      }),
      expect.objectContaining({
        kind: "paragraph-format",
        targetBlockId: "33333333",
        properties: {
          styleId: SECOND_SPLIT_FORMATTING.styleId,
          alignment: SECOND_SPLIT_FORMATTING.alignment,
          spacing: SECOND_SPLIT_FORMATTING.spacing,
        },
      }),
    ]);
    expect(
      (await mainDocumentXml(result.value.buffer)).match(/<w:pPrChange\b/gu),
    ).toHaveLength(2);
    await expectReviewedProjection(
      result.value.buffer,
      "accept",
      SPLIT_PROJECTION,
    );
    await expectReviewedProjection(
      result.value.buffer,
      "reject",
      JOINED_PROJECTION,
    );
  });

  test("the reverse merge carries the joined paragraph's style, alignment, and spacing", async () => {
    const result = await compareDocx(
      await splitDocument(),
      await joinedDocument(),
      OPTIONS,
    );
    if (result.isErr()) {
      throw result.error;
    }

    expect(result.value.verification).toEqual({ status: "verified" });
    expect(result.value.unsupported).toEqual([]);
    expect(result.value.changes).toEqual([
      expect.objectContaining({ kind: "merge" }),
      expect.objectContaining({
        kind: "paragraph-format",
        targetBlockId: "11111111",
        properties: {
          styleId: JOINED_FORMATTING.styleId,
          alignment: JOINED_FORMATTING.alignment,
          spacing: JOINED_FORMATTING.spacing,
        },
      }),
    ]);
    expect(
      (await mainDocumentXml(result.value.buffer)).match(/<w:pPrChange\b/gu),
    ).toHaveLength(1);
    await expectReviewedProjection(
      result.value.buffer,
      "accept",
      JOINED_PROJECTION,
    );
    await expectReviewedProjection(
      result.value.buffer,
      "reject",
      SPLIT_PROJECTION,
    );
  });

  test.each([
    {
      label: "split",
      baseBlocks: JOINED_BLOCKS,
      revisedBlocks: SPLIT_BLOCKS,
      accepted: [...SPLIT_PROJECTION, EMPTY_CARRIER_PROJECTION],
      rejected: [...JOINED_PROJECTION, EMPTY_CARRIER_PROJECTION],
    },
    {
      label: "merge",
      baseBlocks: SPLIT_BLOCKS,
      revisedBlocks: JOINED_BLOCKS,
      accepted: [...JOINED_PROJECTION, EMPTY_CARRIER_PROJECTION],
      rejected: [...SPLIT_PROJECTION, EMPTY_CARRIER_PROJECTION],
    },
  ] as const)(
    "round-trips a formatting $label inside a table-cell container",
    async ({ baseBlocks, revisedBlocks, accepted, rejected }) => {
      const result = await compareDocx(
        await tableDocumentWith(baseBlocks),
        await tableDocumentWith(revisedBlocks),
        OPTIONS,
      );
      if (result.isErr()) {
        throw result.error;
      }

      expect(result.value.verification).toEqual({ status: "verified" });
      expect(result.value.unsupported).toEqual([]);
      await expectReviewedProjection(result.value.buffer, "accept", accepted);
      await expectReviewedProjection(result.value.buffer, "reject", rejected);
    },
  );

  // Legacy refuses the split; canonical folds its formatting into the
  // pending change (same author), and rejecting restores the original.
  test.each(SESSIONS)("%s: split over a pending pPrChange", async (session) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(
      await joinedDocument(),
      {
        session,
      },
    );
    const blockId = reviewer.snapshot().blocks.at(0)?.id;
    if (!blockId) {
      panic("expected a joined paragraph block id");
    }
    expect(
      reviewer.applyDocumentOperations(
        {
          version: 1,
          mode: "tracked-changes",
          operations: [
            {
              id: "pending",
              type: "setBlockParagraphProperties",
              blockId,
              properties: { alignment: "both" },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      ).skipped,
    ).toEqual([]);

    const outcome = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: "tracked-changes",
        atomic: true,
        operations: [
          {
            id: "split",
            type: "splitBlock",
            blockId,
            offset: 5,
            separator: " ",
            firstParagraphProperties: {
              styleId: FIRST_SPLIT_FORMATTING.styleId,
            },
            secondParagraphProperties: {
              styleId: SECOND_SPLIT_FORMATTING.styleId,
            },
          },
        ],
      },
      { undefinedReferences: "refuse" },
    );

    if (session === "canonical") {
      expect(outcome.status).toBe("committed");
      const saved = await reviewer.toBuffer();
      const rejecting = await FolioDocxReviewer.fromBuffer(saved, { session });
      rejecting.rejectAll();
      expect(projectedBlocks(rejecting)).toEqual(JOINED_PROJECTION);
      const accepting = await FolioDocxReviewer.fromBuffer(saved, { session });
      accepting.acceptAll();
      expect(accepting.snapshot().blocks.map(({ text }) => text)).toEqual([
        "Alpha",
        "Beta",
      ]);
      return;
    }
    expect(outcome.status).toBe("rejected");
    expect(outcome.applied).toEqual([]);
    expect(outcome.skipped).toEqual([
      { id: "split", reason: "pendingParagraphPropertyChange" },
    ]);
    expect(reviewer.snapshot().blocks.map(({ text }) => text)).toEqual([
      "Alpha Beta",
    ]);
  });

  // Legacy refuses the merge; canonical folds its formatting into the
  // pending change (same author), and rejecting restores the original.
  test.each(SESSIONS)("%s: merge over a pending pPrChange", async (session) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await splitDocument(), {
      session,
    });
    const blockId = reviewer.snapshot().blocks.at(0)?.id;
    if (!blockId) {
      panic("expected a split paragraph block id");
    }
    expect(
      reviewer.applyDocumentOperations(
        {
          version: 1,
          mode: "tracked-changes",
          operations: [
            {
              id: "pending",
              type: "setBlockParagraphProperties",
              blockId,
              properties: { alignment: "both" },
            },
          ],
        },
        { undefinedReferences: "refuse" },
      ).skipped,
    ).toEqual([]);

    const outcome = reviewer.applyDocumentOperations(
      {
        version: 1,
        mode: "tracked-changes",
        atomic: true,
        operations: [
          {
            id: "merge",
            type: "mergeBlockWithNext",
            blockId,
            separator: " ",
            mergedParagraphProperties: { styleId: JOINED_FORMATTING.styleId },
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );

    if (session === "canonical") {
      expect(outcome.status).toBe("committed");
      const saved = await reviewer.toBuffer();
      const rejecting = await FolioDocxReviewer.fromBuffer(saved, { session });
      rejecting.rejectAll();
      expect(projectedBlocks(rejecting)).toEqual(SPLIT_PROJECTION);
      const accepting = await FolioDocxReviewer.fromBuffer(saved, { session });
      accepting.acceptAll();
      expect(accepting.snapshot().blocks.map(({ text }) => text)).toEqual([
        "Alpha Beta",
      ]);
      return;
    }
    expect(outcome.status).toBe("rejected");
    expect(outcome.applied).toEqual([]);
    expect(outcome.skipped).toEqual([
      { id: "merge", reason: "pendingParagraphPropertyChange" },
    ]);
    expect(reviewer.snapshot().blocks.map(({ text }) => text)).toEqual([
      "Alpha",
      "Beta",
    ]);
  });
});

const LIST_LEVEL_INDENT = 720;

type ListItem = { paraId: string; text: string; ilvl: number };

const listDocumentWith = async (
  items: readonly ListItem[],
): Promise<ArrayBuffer> => {
  const document = createEmptyDocument();
  document.package.numbering = {
    abstractNums: [
      {
        abstractNumId: 1,
        levels: [0, 1, 2].map((ilvl) => ({
          ilvl,
          numFmt: "decimal",
          lvlText: `%${String(ilvl + 1)}.`,
          pPr: {
            indentLeft: LIST_LEVEL_INDENT * (ilvl + 1),
            indentFirstLine: -360,
            hangingIndent: true,
          },
        })),
      },
    ],
    nums: [{ numId: 1, abstractNumId: 1 }],
  };
  document.package.document.content = items.map(({ paraId, text, ilvl }) => ({
    type: "paragraph",
    paraId,
    textId: paraId,
    formatting: { numPr: paragraphNumberingReference({ numId: 1, ilvl }) },
    content: [{ type: "run", content: [{ type: "text", text }] }],
  }));
  return await createDocx(document);
};

const listProjection = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map((block) => {
    const { text, statedNumbering, directIndentation } =
      expectParagraphBlock(block);
    return { text, statedNumbering, directIndentation };
  });

const listItemProjection = ({ text, ilvl }: Omit<ListItem, "paraId">) => ({
  text,
  statedNumbering: paragraphNumberingReference({ numId: 1, ilvl }),
  directIndentation: undefined,
});

describe("merging list items of different levels", () => {
  const base = [
    { paraId: "55555555", text: "Alpha.", ilvl: 1 },
    { paraId: "66666666", text: "Beta.", ilvl: 2 },
  ] as const;
  const merged = [{ paraId: "55555555", text: "Alpha. Beta.", ilvl: 1 }];

  // The joined item takes the first item's level; its indentation stays the
  // numbering level's, never a direct indentation the target does not state.
  test.each(SESSIONS)(
    "%s: the joined item inherits its level's indentation",
    async (session) => {
      const result = await compareDocx(
        await listDocumentWith(base),
        await listDocumentWith(merged),
        { ...OPTIONS, session },
      );
      if (result.isErr()) {
        throw result.error;
      }
      expect(result.value.verification).toEqual({ status: "verified" });
      expect(await mainDocumentXml(result.value.buffer)).not.toContain(
        "<w:ind",
      );

      const accepting = await FolioDocxReviewer.fromBuffer(
        result.value.buffer,
        { session },
      );
      accepting.acceptAll();
      expect(listProjection(accepting)).toEqual(merged.map(listItemProjection));
      expect(await mainDocumentXml(await accepting.toBuffer())).not.toContain(
        "<w:ind",
      );

      const rejecting = await FolioDocxReviewer.fromBuffer(
        result.value.buffer,
        { session },
      );
      rejecting.rejectAll();
      expect(listProjection(rejecting)).toEqual(base.map(listItemProjection));
    },
  );
});
