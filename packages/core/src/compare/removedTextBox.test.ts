/**
 * A text box the revised document no longer has goes with the run holding
 * it: the comparison deletes that run, so accepting leaves no box, empty or
 * not, while the paragraph that anchored it stays.
 */
import { describe, expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Document,
  ParagraphContent,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { compareDocx } from "./compare";

const OPTIONS = {
  author: "compare",
  timestamp: "2026-12-07T12:00:00.000Z",
} as const;

const text = (value: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const textBox = (paragraphs: readonly string[]): ParagraphContent => ({
  type: "run",
  content: [
    {
      type: "shape",
      shape: {
        type: "shape",
        shapeType: "textBox",
        id: "42",
        size: { width: 1_828_800, height: 914_400 },
        textBody: {
          content: paragraphs.map((value) => ({
            type: "paragraph",
            content: value === "" ? [] : [text(value)],
          })),
        },
      },
    },
  ],
});

const build = (content: readonly BlockContent[]): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  document.package.document.content = [...content];
  return createDocx(document);
};

/** The anchoring paragraph's own text, around the box. */
const ANCHORS = {
  "an empty paragraph": { before: "", after: "" },
  "text before the box": { before: "Anchor clause.", after: "" },
  "text after the box": { before: "", after: "Anchor clause." },
  "text on both sides": { before: "Opening.", after: "Closing." },
} as const satisfies Record<string, { before: string; after: string }>;

const shapesIn = (blocks: readonly BlockContent[]): number =>
  blocks
    .flatMap((block) => (block.type === "paragraph" ? block.content : []))
    .filter(
      (item) =>
        item.type === "run" &&
        item.content.some((node) => node.type === "shape"),
    ).length;

const BOXED = ["Boxed clause.", "Second boxed clause."];
const KEPT = ["Kept box clause."];

/** The boxes the anchoring paragraph holds in each document. */
const REVISIONS = {
  "keeps no box": { base: [BOXED], revised: [], shapes: 0 },
  "keeps the box, empty": { base: [BOXED], revised: [[""]], shapes: 1 },
  "keeps the other box": { base: [BOXED, KEPT], revised: [KEPT], shapes: 1 },
} as const satisfies Record<
  string,
  {
    base: readonly (readonly string[])[];
    revised: readonly (readonly string[])[];
    shapes: number;
  }
>;

describe("a text box the revised document removes", () => {
  for (const [anchorName, { before, after }] of Object.entries(ANCHORS))
    for (const [revisionName, { base, revised, shapes }] of Object.entries(
      REVISIONS,
    ))
      test(`goes with its run, its anchor kept: ${anchorName}, ${revisionName}`, async () => {
        const anchor = (
          boxes: readonly (readonly string[])[],
        ): BlockContent => ({
          type: "paragraph",
          content: [
            ...(before === "" ? [] : [text(before)]),
            ...boxes.map((paragraphs) => textBox(paragraphs)),
            ...(after === "" ? [] : [text(after)]),
          ],
        });
        const tail: BlockContent = {
          type: "paragraph",
          content: [text("Closing clause.")],
        };
        const result = await compareDocx(
          await build([anchor(base), tail]),
          await build([anchor(revised), tail]),
          OPTIONS,
        );
        if (result.isErr()) throw result.error;
        expect(result.value.verification).toEqual({ status: "verified" });
        const accepted = await FolioDocxReviewer.fromBuffer(
          result.value.buffer,
          { author: "check" },
        );
        accepted.acceptAll();
        expect(shapesIn(accepted.toDocument().package.document.content)).toBe(
          shapes,
        );
      });
});
