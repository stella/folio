/**
 * A paragraph a comparison deletes, mark and all, right before a table it
 * inserts goes on acceptance once nothing of its own content is left. The
 * comment anchors it holds are no such content: the resolution hands them to
 * a neighbour. The inline atom match reads the story the same way, so a
 * supported atom elsewhere in the story still lines up.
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

const COMMENT_ID = 4;

const text = (value: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const reference: ParagraphContent = {
  type: "run",
  content: [{ type: "commentReference", id: COMMENT_ID }],
};

const KEPT = "Keep this clause.";
const REMOVED = "Remove this clause.";

/** A paragraph holding a whole comment: its range and its reference. */
const COMMENTED: readonly ParagraphContent[] = [
  { type: "commentRangeStart", id: COMMENT_ID },
  text(REMOVED),
  { type: "commentRangeEnd", id: COMMENT_ID },
  reference,
];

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

type BuildOptions = {
  content: readonly BlockContent[];
  comment: "anchored" | "absent";
};

const build = ({ content, comment }: BuildOptions): Promise<ArrayBuffer> => {
  const document: Document = createEmptyDocument();
  if (comment === "anchored")
    document.package.document.comments = [
      {
        id: COMMENT_ID,
        author: "Reviewer",
        content: [{ type: "paragraph", content: [text("Why?")] }],
      },
    ];
  document.package.document.content = [...content];
  return createDocx(document);
};

describe("a deleted paragraph holding comment anchors before an inserted table", () => {
  test("leaves the story's inline atoms alignable", async () => {
    const result = await compareDocx(
      await build({
        content: [
          { type: "paragraph", content: [text(KEPT)] },
          { type: "paragraph", content: [...COMMENTED] },
          pageField,
        ],
        comment: "anchored",
      }),
      await build({
        content: [
          { type: "paragraph", content: [text(KEPT)] },
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [
                  {
                    type: "tableCell",
                    content: [{ type: "paragraph", content: [text("Cell.")] }],
                  },
                ],
              },
            ],
          },
          pageField,
        ],
        comment: "absent",
      }),
      OPTIONS,
    );
    if (result.isErr()) throw result.error;
    expect(result.value.verification).toEqual({ status: "verified" });
  });
});
