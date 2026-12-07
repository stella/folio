/**
 * A tracked run holding a text box is a change whether or not the paragraph
 * holds anything else. A box that is all of its paragraph is lifted out of it
 * with no anchor left, and its revision is listed and resolved all the same.
 */
import { describe, expect, test } from "bun:test";

import { createDocx } from "../docx/rezip";
import type {
  BlockContent,
  Document,
  ParagraphContent,
} from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const REVISION_ID = 7;

const text = (value: string): ParagraphContent => ({
  type: "run",
  content: [{ type: "text", text: value }],
});

const boxRun: ParagraphContent = {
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
          content: [{ type: "paragraph", content: [text("Boxed clause.")] }],
        },
      },
    },
  ],
};

const REVISIONS = {
  insertion: { accept: 1, reject: 0 },
  deletion: { accept: 0, reject: 1 },
} as const satisfies Record<
  "insertion" | "deletion",
  Record<"accept" | "reject", number>
>;

/** What else the paragraph holding the box has. */
const HOSTS = {
  "nothing else": [],
  "text before the box": [text("Anchor clause.")],
} as const satisfies Record<string, readonly ParagraphContent[]>;

const reviewerWith = async (
  revision: keyof typeof REVISIONS,
  host: readonly ParagraphContent[],
): Promise<FolioDocxReviewer> => {
  const document: Document = createEmptyDocument();
  const content: BlockContent[] = [
    {
      type: "paragraph",
      content: [
        ...host,
        {
          type: revision,
          info: {
            id: REVISION_ID,
            author: "author",
            date: "2026-12-07T12:00:00Z",
          },
          content: [boxRun],
        },
      ],
    },
    { type: "paragraph", content: [text("Closing clause.")] },
  ];
  document.package.document.content = content;
  return FolioDocxReviewer.fromBuffer(await createDocx(document), {
    author: "reviewer",
  });
};

const shapesIn = (blocks: readonly BlockContent[]): number =>
  blocks
    .flatMap((block) => (block.type === "paragraph" ? block.content : []))
    .filter(
      (item) =>
        item.type === "run" &&
        item.content.some((node) => node.type === "shape"),
    ).length;

describe("a tracked run holding a text box", () => {
  for (const [revision, boxes] of Object.entries(REVISIONS) as [
    keyof typeof REVISIONS,
    (typeof REVISIONS)[keyof typeof REVISIONS],
  ][])
    for (const [hostName, host] of Object.entries(HOSTS))
      for (const decision of ["accept", "reject"] as const)
        test(`${revision}, ${hostName}: is listed once and resolves on ${decision}`, async () => {
          const reviewer = await reviewerWith(revision, host);
          expect(
            reviewer.getChanges().map(({ id, type }) => ({ id, type })),
          ).toEqual([{ id: REVISION_ID, type: revision }]);
          const resolution =
            decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
          expect(resolution).toEqual({ resolved: 1, skipped: [] });
          expect(reviewer.getChanges()).toEqual([]);
          const blocks = reviewer.toDocument().package.document.content;
          expect(shapesIn(blocks)).toBe(boxes[decision]);
          expect(
            blocks.flatMap((block) =>
              block.type === "paragraph"
                ? block.content.filter(
                    ({ type }) => type === "insertion" || type === "deletion",
                  )
                : [],
            ),
          ).toEqual([]);
        });
});

const reviewerOf = async (
  content: BlockContent[],
): Promise<FolioDocxReviewer> => {
  const document: Document = createEmptyDocument();
  document.package.document.content = content;
  return FolioDocxReviewer.fromBuffer(await createDocx(document), {
    author: "reviewer",
  });
};

const wrapped = (
  type: keyof typeof REVISIONS,
  id: number,
  content: ParagraphContent[],
): ParagraphContent => ({
  type,
  info: { id, author: "author", date: "2026-12-07T12:00:00Z" },
  content,
});

describe("two text boxes in one tracked run wrapper", () => {
  for (const [revision, boxes] of Object.entries(REVISIONS) as [
    keyof typeof REVISIONS,
    (typeof REVISIONS)[keyof typeof REVISIONS],
  ][])
    for (const decision of ["accept", "reject"] as const)
      test(`${revision}: is listed once and resolves on ${decision}`, async () => {
        const reviewer = await reviewerOf([
          {
            type: "paragraph",
            content: [wrapped(revision, REVISION_ID, [boxRun, boxRun])],
          },
          { type: "paragraph", content: [text("Closing clause.")] },
        ]);
        expect(
          reviewer.getChanges().map(({ id, type }) => ({ id, type })),
        ).toEqual([{ id: REVISION_ID, type: revision }]);
        const resolution =
          decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
        expect(resolution).toEqual({ resolved: 1, skipped: [] });
        expect(shapesIn(reviewer.toDocument().package.document.content)).toBe(
          2 * boxes[decision],
        );
      });
});

/** A box whose one paragraph is a `contentLocked` control holding revision 8. */
const lockedBoxRun = (revision: keyof typeof REVISIONS): ParagraphContent => ({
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
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "inlineSdt",
                  properties: {
                    id: 9,
                    sdtType: "richText",
                    lock: "contentLocked",
                  },
                  content: [
                    text("Locked "),
                    wrapped(revision, 8, [text("clause.")]),
                  ],
                },
              ],
            },
          ],
        },
      },
    },
  ],
});

describe("a text box whose revision removes it", () => {
  for (const [revision, decision] of [
    ["deletion", "accept"],
    ["insertion", "reject"],
  ] as const)
    test(`${revision}: ${decision}ing it is held with the locked control's revision it would take along`, async () => {
      const reviewer = await reviewerOf([
        {
          type: "paragraph",
          content: [wrapped(revision, REVISION_ID, [lockedBoxRun(revision)])],
        },
        { type: "paragraph", content: [text("Closing clause.")] },
      ]);
      const resolution =
        decision === "accept" ? reviewer.acceptAll() : reviewer.rejectAll();
      expect(resolution).toMatchObject({
        resolved: 0,
        skipped: [
          { id: REVISION_ID, reason: "contentControlLock" },
          { id: 8, reason: "contentControlLock" },
        ],
      });
      expect(reviewer.getChanges().map(({ id }) => id)).toEqual([
        REVISION_ID,
        8,
      ]);
    });
});
