/**
 * A block put before a paragraph whose break is pending removal copies the
 * properties of the paragraph its join leaves, read as the batch runs: a
 * paragraph an earlier insertion of the batch put in that join, which keeps
 * words, is the one the join leaves then, as one insertion at a time finds.
 * A paragraph going whole, which no words join, is copied as it is.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

const open = async (markdown: string, emptied?: number) => {
  const document = fromMarkdown(markdown);
  if (emptied !== undefined) {
    const block = document.package.document.content[emptied];
    if (block?.type !== "paragraph") throw new Error("Missing fixture");
    block.content = [];
  }
  return FolioDocxReviewer.fromBuffer(await createDocx(document), {
    author: "Editor",
    session: "canonical",
  });
};

const apply = (
  reviewer: FolioDocxReviewer,
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode: "tracked-changes",
      operations,
    },
    { undefinedReferences: "refuse" },
  ).skipped;

/** Each accepted block's text with its kind and label. */
const accepted = (reviewer: FolioDocxReviewer) => {
  reviewer.acceptAll();
  return reviewer
    .getContent()
    .map(({ text, kind, displayLabel }) => [text, kind, displayLabel ?? null]);
};

const ids = (reviewer: FolioDocxReviewer) =>
  reviewer.getContent().map(({ id }) => id);

// With no words, the joined paragraph goes whole once accepted, and the
// insertion put before it copies it as it is: a plain paragraph.
test.each([
  ["words", undefined, "listItem"],
  ["no words", 1, "paragraph"],
] as const)(
  "an insertion beside a join an earlier insertion now ends copies that paragraph, as one at a time (joined paragraph with %s)",
  async (_, emptied, kind) => {
    const markdown = ["Opening words.", "Joined words.", "Last words."].join(
      "\n\n",
    );
    const prepare = async () => {
      const reviewer = await open(markdown, emptied);
      const [, , last] = ids(reviewer);
      if (last === undefined) throw new Error("Missing fixture");
      // The last paragraph keeps its break and loses its words, and becomes a
      // bullet: the joined paragraph's break goes into it, keeping no words.
      expect(
        apply(reviewer, [{ id: "d", type: "deleteBlock", blockId: last }]),
      ).toEqual([]);
      expect(
        apply(reviewer, [
          {
            id: "p",
            type: "setBlockParagraphProperties",
            blockId: last,
            properties: { numbering: { kind: "newList", format: "bullet" } },
          },
        ]),
      ).toEqual([]);
      return reviewer;
    };
    const probe = await prepare();
    const [, joined, last] = ids(probe);
    if (joined === undefined || last === undefined)
      throw new Error("Missing fixture");
    const insertions: FolioDocumentOperation[] = [
      {
        id: "written",
        type: "insertBeforeBlock",
        blockId: last,
        text: "Written",
      },
      {
        id: "notice",
        type: "insertBeforeBlock",
        blockId: joined,
        text: "Notice",
      },
    ];

    const batch = await prepare();
    expect(apply(batch, insertions)).toEqual([]);
    const oneAtATime = await prepare();
    for (const insertion of insertions)
      expect(apply(oneAtATime, [insertion])).toEqual([]);
    const result = accepted(batch);
    expect(result).toEqual(accepted(oneAtATime));
    expect(result.find(([text]) => text === "Notice")?.[1]).toBe(kind);
  },
);

test("an insertion before a paragraph going whole copies that paragraph", async () => {
  const reviewer = await open(["Alpha words.", "# Beta"].join("\n\n"));
  const [alpha] = ids(reviewer);
  if (alpha === undefined) throw new Error("Missing fixture");
  expect(
    apply(reviewer, [{ id: "d", type: "deleteBlock", blockId: alpha }]),
  ).toEqual([]);
  expect(
    apply(reviewer, [
      { id: "i", type: "insertBeforeBlock", blockId: alpha, text: "Inserted" },
    ]),
  ).toEqual([]);
  expect(accepted(reviewer)).toEqual([
    ["Inserted", "paragraph", null],
    ["Beta", "heading", "Heading1"],
  ]);
});

for (const mode of ["direct", "tracked-changes", "suggested"] as const)
  for (const words of ["kept", "deleted"] as const)
    for (const type of ["deleteBlock", "mergeBlockWithNext"] as const)
      test(`${mode}: an insertion beside a pending join copies where the join ends, whatever takes that paragraph (${type}, ${words} words)`, async () => {
        const prepare = async () => {
          const reviewer = await open("# Joined\n\nLast words.\n\nAfter.");
          const [joined, last] = ids(reviewer);
          if (joined === undefined || last === undefined)
            throw new Error("Missing fixture");
          const pending: FolioDocumentOperation[] = [
            { id: "join", type: "mergeBlockWithNext", blockId: joined },
            ...(words === "deleted"
              ? [
                  {
                    id: "words",
                    type: "replaceBlock",
                    blockId: last,
                    text: "",
                  } as const,
                ]
              : []),
          ];
          for (const operation of pending)
            expect(apply(reviewer, [operation])).toEqual([]);
          return { reviewer, joined, last };
        };
        const { joined, last } = await prepare();
        for (const anchor of type === "deleteBlock"
          ? [joined]
          : [joined, last]) {
          for (const inheritFormatting of [true, false]) {
            const insertion: FolioDocumentOperation = {
              id: "insert",
              type: "insertBeforeBlock",
              blockId: anchor,
              text: "Inserted",
              inheritFormatting,
            };
            const taking: FolioDocumentOperation = {
              id: "take",
              type,
              blockId: last,
            };
            const result = async (
              groups: readonly (readonly FolioDocumentOperation[])[],
            ) => {
              const { reviewer } = await prepare();
              for (const operations of groups)
                expect(
                  reviewer.applyDocumentOperations(
                    {
                      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
                      mode,
                      operations: [...operations],
                    },
                    { undefinedReferences: "refuse" },
                  ).skipped,
                ).toEqual([]);
              return reviewer
                .getContent()
                .map(({ text, kind, styleId }) => [
                  text,
                  kind,
                  styleId ?? null,
                ]);
            };
            const oneAtATime = await result([[insertion], [taking]]);
            expect(await result([[insertion, taking]])).toEqual(oneAtATime);
            expect(await result([[taking, insertion]])).toEqual(oneAtATime);
          }
        }
      });
