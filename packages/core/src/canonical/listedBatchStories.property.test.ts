/**
 * Multi-story batch contract test: every listed-order operation type across
 * every story that has a body (main, header, footer, footnote, endnote), as a
 * batch of two against the same two as single calls.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import fc from "fast-check";

import { itemAt } from "../../../../test/itemAt";
import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import {
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
} from "../ai-edits/headless";
import { hashFolioAIBlockText } from "../ai-edits/snapshot";
import type { FolioDocumentOperation } from "../document-operations";
import { createDocx } from "../docx/rezip";
import type { Document, Paragraph } from "../types/document";

const para = (paraId: string, text: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

const buildMultiStoryDoc = (): Document => ({
  package: {
    headers: new Map([
      [
        "rIdHeader1",
        {
          type: "header",
          hdrFtrType: "default",
          content: [
            para("0000A100", "Header alpha words"),
            para("0000A101", "Header bravo words"),
            para("0000A102", "Header charlie words"),
          ],
        },
      ],
    ]),
    footers: new Map([
      [
        "rIdFooter1",
        {
          type: "footer",
          hdrFtrType: "default",
          content: [
            para("0000B100", "Footer alpha words"),
            para("0000B101", "Footer bravo words"),
            para("0000B102", "Footer charlie words"),
          ],
        },
      ],
    ]),
    footnotes: [
      {
        type: "footnote",
        id: 1,
        content: [
          para("0000C100", "Footnote alpha words"),
          para("0000C101", "Footnote bravo words"),
          para("0000C102", "Footnote charlie words"),
        ],
      },
    ],
    endnotes: [
      {
        type: "endnote",
        id: 1,
        content: [
          para("0000D100", "Endnote alpha words"),
          para("0000D101", "Endnote bravo words"),
          para("0000D102", "Endnote charlie words"),
        ],
      },
    ],
    document: {
      sections: [
        {
          properties: {
            headerReferences: [{ type: "default", rId: "rIdHeader1" }],
            footerReferences: [{ type: "default", rId: "rIdFooter1" }],
          },
          content: [],
        },
      ],
      content: [
        {
          type: "paragraph",
          paraId: "00000100",
          content: [
            {
              type: "run",
              content: [{ type: "text", text: "Main alpha words" }],
            },
            { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
          ],
        },
        {
          type: "paragraph",
          paraId: "00000101",
          content: [
            {
              type: "run",
              content: [{ type: "text", text: "Main bravo words" }],
            },
            { type: "run", content: [{ type: "endnoteRef", id: 1 }] },
          ],
        },
        para("00000102", "Main charlie words"),
      ],
    },
  },
});

const STORIES: readonly FolioEditableDocumentStoryHandle[] = [
  { type: "main" },
  { type: "header", relationshipId: "rIdHeader1" },
  { type: "footer", relationshipId: "rIdFooter1" },
  { type: "footnote", noteId: 1 },
  { type: "endnote", noteId: 1 },
];

type OpKind =
  | "replaceBlock"
  | "replaceInBlock"
  | "insertBeforeBlock"
  | "insertAfterBlock"
  | "deleteBlock"
  | "splitBlock"
  | "mergeBlockWithNext"
  | "setBlockParagraphProperties"
  | "commentOnBlock"
  | "commentOnBlockQuoted"
  | "insertTable"
  | "insertSignatureTable"
  | "replaceRange"
  | "formatRange"
  | "commentOnRange"
  | "deleteNote";

type OperationPair = {
  storyIdx: number;
  kind1: OpKind;
  kind2: OpKind;
  mode: "direct" | "tracked-changes";
};

const ALL_OP_KINDS: readonly OpKind[] = [
  "replaceBlock",
  "replaceInBlock",
  "insertBeforeBlock",
  "insertAfterBlock",
  "deleteBlock",
  "splitBlock",
  "mergeBlockWithNext",
  "setBlockParagraphProperties",
  "commentOnBlock",
  "commentOnBlockQuoted",
  "insertTable",
  "insertSignatureTable",
  "replaceRange",
  "formatRange",
  "commentOnRange",
  "deleteNote",
];

const buildOp = ({
  id,
  kind,
  blockId,
  text,
}: {
  id: string;
  kind: OpKind;
  blockId: string;
  text: string;
}): FolioDocumentOperation => {
  const word = text.split(" ")[1] ?? "alpha";
  const range = {
    type: "textRange" as const,
    story: "main" as const,
    blockId,
    startOffset: 0,
    endOffset: Math.min(text.length, 4),
    selectedTextHash: hashFolioAIBlockText(
      text.slice(0, Math.min(text.length, 4)),
    ),
  };
  switch (kind) {
    case "replaceBlock":
      return { id, type: "replaceBlock", blockId, text: `Replaced ${id}` };
    case "replaceInBlock":
      return {
        id,
        type: "replaceInBlock",
        blockId,
        find: word,
        replace: `${word}_${id}`,
      };
    case "insertBeforeBlock":
      return { id, type: "insertBeforeBlock", blockId, text: `Before ${id}` };
    case "insertAfterBlock":
      return { id, type: "insertAfterBlock", blockId, text: `After ${id}` };
    case "deleteBlock":
      return { id, type: "deleteBlock", blockId };
    case "splitBlock":
      return { id, type: "splitBlock", blockId, offset: 5 };
    case "mergeBlockWithNext":
      return { id, type: "mergeBlockWithNext", blockId };
    case "setBlockParagraphProperties":
      return {
        id,
        type: "setBlockParagraphProperties",
        blockId,
        properties: { alignment: "center" },
      };
    case "commentOnBlock":
      return {
        id,
        type: "commentOnBlock",
        blockId,
        comment: { text: `Note ${id}` },
      };
    case "commentOnBlockQuoted":
      return {
        id,
        type: "commentOnBlock",
        blockId,
        quote: word,
        comment: { text: `Quote ${id}` },
      };
    case "insertTable":
      return {
        id,
        type: "insertTable",
        blockId,
        position: "after",
        rows: [["T1", "T2"]],
      };
    case "insertSignatureTable":
      return {
        id,
        type: "insertSignatureTable",
        blockId,
        position: "after",
        parties: [
          { name: "Buyer", signatories: [{ name: "Alice" }] },
          { name: "Seller", signatories: [{ name: "Bob" }] },
        ],
      };
    case "replaceRange":
      return { id, type: "replaceRange", range, replace: `Rng_${id}` };
    case "formatRange":
      return { id, type: "formatRange", range, formatting: { bold: true } };
    case "commentOnRange":
      return {
        id,
        type: "commentOnRange",
        range,
        comment: { text: `RangeNote ${id}` },
      };
    case "deleteNote":
      return { id, type: "deleteNote", blockId, marker: "[^1]" };
    default: {
      const unreachable: never = kind;
      return unreachable;
    }
  }
};

describe("listed-order batch across all stories with a body", () => {
  test(
    "batch of two matches two single calls across every story and operation type",
    async () => {
      const bytes = await createDocx(buildMultiStoryDoc());

      const pairArb = fc.record({
        storyIdx: fc.integer({ min: 0, max: STORIES.length - 1 }),
        kind1: fc.constantFrom(...ALL_OP_KINDS),
        kind2: fc.constantFrom(...ALL_OP_KINDS),
        mode: fc.constantFrom("direct" as const, "tracked-changes" as const),
      });

      const nothingSeen = () => ({
        stories: new Set<string>(),
        kinds: new Set<OpKind>(),
      });
      const pairs = ({ stories, kinds }: ReturnType<typeof nothingSeen>) =>
        fc.asyncProperty(pairArb, async ({ storyIdx, kind1, kind2, mode }) => {
          const story = STORIES[storyIdx] ?? panic("No such story");
          const isMain = story.type === "main";
          // Public textRange / deleteNote only target the main story.
          const mainOnly = (k: OpKind) =>
            k === "replaceRange" ||
            k === "formatRange" ||
            k === "commentOnRange" ||
            k === "deleteNote";
          const k1 = !isMain && mainOnly(kind1) ? "replaceInBlock" : kind1;
          const k2 =
            !isMain && mainOnly(kind2) ? "commentOnBlockQuoted" : kind2;
          stories.add(story.type);
          kinds.add(k1);
          kinds.add(k2);

          const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
          const blocks = (reviewer.snapshotStory(story) ?? panic("No story"))
            .blocks;
          const operations = [k1, k2].map((kind, index) => {
            const block = itemAt(blocks, index);
            return buildOp({
              id: `op${String(index + 1)}`,
              kind,
              blockId: block.id,
              text: block.text,
            });
          });
          await expectBatchEqualsReplay({ bytes, mode, story, operations });
        });
      await assertProperty(pairs(nothingSeen()), {
        id: "batch of two matches two single calls across every story and operation type",
        numRuns: 80,
        // Include one example per op kind so coverage of every kind is
        // deterministic across random seeds.
        examples: ALL_OP_KINDS.map((kind1, index): [OperationPair] => [
          {
            storyIdx:
              kind1 === "deleteNote" ||
              kind1 === "commentOnRange" ||
              kind1 === "replaceRange" ||
              kind1 === "formatRange"
                ? 0
                : index % 5,
            kind1,
            kind2: "replaceInBlock" as const,
            mode: "direct" as const,
          },
        ]),
      });

      // What the draw reaches is checked on a fixed sample, not on the draw.
      const reached = nothingSeen();
      await checkCoverageSample(pairs(reached), 80);

      expect<string[]>([...reached.stories].sort()).toEqual([
        "endnote",
        "footer",
        "footnote",
        "header",
        "main",
      ]);
      expect<string[]>([...reached.kinds].sort()).toEqual(
        [...ALL_OP_KINDS].sort(),
      );
    },
    propertyTestTimeout(60_000),
  );
});
