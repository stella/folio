/**
 * A text box goes with the run holding it: once a comparison deletes a
 * paragraph and the text box it anchors, accepting leaves none of the box's
 * paragraphs, including the last one, whose mark no deletion can carry. The
 * inline atom match and the run formatting match read the story the same way,
 * so a supported atom elsewhere in the story still lines up.
 */
import { describe, expect, test } from "bun:test";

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

const pageField: BlockContent = {
  type: "paragraph",
  content: [
    text("Page "),
    {
      type: "simpleField",
      fieldType: "PAGE",
      instruction: " PAGE ",
      content: [text("1")],
    },
  ],
};

const KEPT = "Keep this clause.";
const TAIL = "Closing clause.";

/** The paragraphs a deleted text box holds. */
const BOXES = {
  "one paragraph": ["Boxed clause."],
  "an empty paragraph": [""],
  "an empty last paragraph": ["Boxed clause.", ""],
  "several paragraphs": ["First boxed clause.", "Second boxed clause."],
} as const satisfies Record<string, readonly string[]>;

const build = (content: readonly BlockContent[]): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  document.package.document.content = [...content];
  return createDocx(document);
};

describe("a paragraph and the text box it anchors, deleted", () => {
  test.each(Object.entries(BOXES))(
    "leaves the story verifiable: %s",
    async (_, paragraphs) => {
      const result = await compareDocx(
        await build([
          { type: "paragraph", content: [text(KEPT)] },
          {
            type: "paragraph",
            content: [text("Remove this clause."), textBox(paragraphs)],
          },
          { type: "paragraph", content: [text(TAIL)] },
          pageField,
        ]),
        await build([
          { type: "paragraph", content: [text(KEPT)] },
          { type: "paragraph", content: [text(TAIL)] },
          pageField,
        ]),
        OPTIONS,
      );
      if (result.isErr()) throw result.error;
      expect(result.value.verification).toEqual({ status: "verified" });
    },
  );
});
