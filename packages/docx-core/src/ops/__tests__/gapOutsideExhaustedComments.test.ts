/**
 * Where a tracked edit writes beside a comment none of whose words stay: the
 * gap moves before the range, past struck content alone.
 */
import { expect, test } from "bun:test";

import type {
  BlockContent,
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../model/document";
import { gapOutsideExhaustedComments } from "../comments";
import { paragraphLength } from "../offsets";
import { OP_STORIES } from "../types";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const struck = (
  ...content: Extract<ParagraphContent, { type: "deletion" }>["content"]
): ParagraphContent => ({
  type: "deletion",
  info: { id: 1, author: "Reviewer" },
  content,
});
const start = { type: "commentRangeStart", id: 4 } as const;
const end = { type: "commentRangeEnd", id: 4 } as const;

const gapAtEnd = (
  content: ParagraphContent[],
  place: (blocks: BlockContent[]) => BlockContent[] = (blocks) => blocks,
) => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content,
  };
  const document: Document = {
    package: {
      document: {
        content: place([
          paragraph,
          {
            type: "paragraph",
            paraId: "00000002",
            content: [struck(run("more")), end, run("next")],
          },
        ]),
      },
    },
  };
  return gapOutsideExhaustedComments({
    document,
    story: OP_STORIES.MAIN,
    paragraph,
    gap: { offset: paragraphLength(paragraph), zeroWidthBefore: 0 },
  }).offset;
};

const inTextBox = (content: BlockContent[]): BlockContent[] => [
  {
    type: "paragraph",
    paraId: "00000010",
    content: [
      {
        type: "run",
        content: [
          {
            type: "shape",
            shape: {
              type: "shape",
              shapeType: "textBox",
              size: { width: 100, height: 100 },
              textBody: {
                content: content.flatMap((block) =>
                  block.type === "paragraph" ? [block] : [],
                ),
              },
            },
          },
        ],
      },
    ],
  },
];

for (const [name, place] of [
  ["the body", undefined],
  ["a text box", inTextBox],
] as const) {
  test(`a range of struck words alone is left behind in ${name}`, () => {
    expect(gapAtEnd([run("keep"), start, struck(run("old"))], place)).toBe(4);
  });
  test(`a range with words that stay keeps the gap in ${name}`, () => {
    expect(gapAtEnd([start, run("keep"), struck(run("old"))], place)).toBe(7);
  });
}

test("an opening inside struck words moves the gap past no word that stays", () => {
  expect(gapAtEnd([struck(start, run("old")), run("keep")])).toBe(7);
});

test.failing(
  "a gap where two kept ranges cross inside a range of struck words alone moves out of that range",
  () => {
    const marks = (id: number) =>
      ({
        start: { type: "commentRangeStart", id },
        end: { type: "commentRangeEnd", id },
      }) as const;
    const kept1 = marks(1);
    const retired = marks(2);
    const kept2 = marks(3);
    const paragraph: Paragraph = {
      type: "paragraph",
      paraId: "00000001",
      content: [
        kept1.start,
        run("x"),
        retired.start,
        struck(run("a")),
        kept2.start,
        kept1.end,
        retired.end,
        run("y"),
        kept2.end,
      ],
    };
    // Between the second range's opening and the first's end.
    const { offset, zeroWidthBefore } = gapOutsideExhaustedComments({
      document: { package: { document: { content: [paragraph] } } },
      story: OP_STORIES.MAIN,
      paragraph,
      gap: { offset: 2, zeroWidthBefore: 1 },
    });
    // The struck range runs from past its opening at 1 to before its end, the
    // third marker at 2.
    const pastOpening = offset > 1 || (offset === 1 && zeroWidthBefore > 0);
    const beforeEnd = offset < 2 || (offset === 2 && zeroWidthBefore < 3);
    expect(pastOpening && beforeEnd).toBe(false);
  },
);

test("a planned deletion leaves only the content outside its source gaps", () => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [start, run("a"), run("b"), end],
  };
  const document = { package: { document: { content: [paragraph] } } };
  const gap = { offset: 2, zeroWidthBefore: 0 };
  const place = (offset: number) =>
    gapOutsideExhaustedComments({
      document,
      story: OP_STORIES.MAIN,
      paragraph,
      gap,
      taken: {
        from: { offset, zeroWidthBefore: offset === 0 ? 1 : 0 },
        to: gap,
      },
    });
  expect(place(0)).toEqual({ offset: 0, zeroWidthBefore: 0 });
  expect(place(1)).toEqual(gap);
});
