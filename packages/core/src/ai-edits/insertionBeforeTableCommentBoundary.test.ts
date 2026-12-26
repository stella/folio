import { expect, test } from "bun:test";

import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import type { FolioDocumentOperation } from "../document-operations";
import { fromMarkdown } from "../markdown/index";
import {
  createDocx,
  FolioDocxReviewer,
  paragraph,
  parseDocx,
  run,
  table,
} from "../server";

const commentedSchedule = () => {
  const document = fromMarkdown("Opening.");
  document.package.document.content.push(
    {
      ...paragraph("This clause ends the first section."),
      sectionProperties: {},
    },
    paragraph([
      { type: "commentRangeStart", id: 41 },
      run("The schedule below is binding."),
    ]),
    table({
      header: ["Item", "Price"],
      rows: [
        ["Widget", "10"],
        ["Gadget", "20"],
      ],
    }),
    paragraph([
      run("Prices exclude taxes."),
      { type: "commentRangeEnd", id: 41 },
      { type: "commentReference", id: 41 },
    ]),
  );
  document.package.document.comments = [
    {
      id: 41,
      author: "Earlier Reviewer",
      content: [paragraph("Check the whole schedule.")],
    },
  ];
  return document;
};

test("inserting before a table after deleting a comment-starting paragraph keeps the comment range aligned across direct and tracked modes", async () => {
  const buffer = await createDocx(commentedSchedule());

  const runMode = async (mode: "direct" | "tracked-changes") => {
    const reviewer = await FolioDocxReviewer.fromBuffer(buffer);
    const blocks = reviewer.snapshot().blocks;
    const beforeTable = blocks.find(
      (block) => block.text === "The schedule below is binding.",
    );
    const firstCell = blocks.find((block) => block.text === "Item");
    expect(beforeTable).toBeDefined();
    expect(firstCell).toBeDefined();
    const deleted = reviewer.applyOperations(
      [{ id: "1", type: "deleteBlock", blockId: beforeTable!.id }],
      { snapshot: reviewer.snapshot(), mode, undefinedReferences: "refuse" },
    );
    expect(deleted.skipped).toEqual([]);
    const inserted = reviewer.applyOperations(
      [
        {
          id: "2",
          type: "insertBeforeBlock",
          blockId: firstCell!.id,
          text: "Schedule",
          tablePlacement: "besideTable",
        },
      ],
      { mode, undefinedReferences: "refuse" },
    );
    expect(inserted.skipped).toEqual([]);
    if (mode === "tracked-changes") reviewer.acceptAll();
    const parsed = await parseDocx(await reviewer.toBuffer());
    const content = parsed.package.document.content;
    const markers: string[] = [];
    for (const block of content) {
      if (
        block.type === "commentRangeStart" ||
        block.type === "commentRangeEnd"
      )
        markers.push(block.type);
      else if (block.type === "paragraph") {
        for (const child of block.content) {
          if (
            child.type === "commentRangeStart" ||
            child.type === "commentRangeEnd"
          )
            markers.push(child.type);
          else if (child.type === "run") {
            const text = child.content
              .map((part) => (part.type === "text" ? part.text : ""))
              .join("");
            if (text === "Schedule") markers.push("Schedule");
          }
        }
      }
    }
    return markers;
  };

  const direct = await runMode("direct");
  const tracked = await runMode("tracked-changes");
  expect(direct).toEqual(["commentRangeStart", "Schedule", "commentRangeEnd"]);
  expect(tracked).toEqual(direct);
});

for (const mode of ["direct", "tracked-changes"] as const)
  test(`a paragraph put before one the batch deletes stays before the comment it opens (${mode})`, async () => {
    const bytes = await createDocx(commentedSchedule());
    const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
    const opener = reviewer
      .snapshot()
      .blocks.find(({ text }) => text === "The schedule below is binding.");
    if (opener === undefined) throw new Error("Missing the comment's opener");
    const operations: FolioDocumentOperation[] = [
      { id: "delete", type: "deleteBlock", blockId: opener.id },
      {
        id: "insert",
        type: "insertBeforeBlock",
        blockId: opener.id,
        text: "Schedule",
      },
    ];
    await expectBatchEqualsReplay({ bytes, operations, mode });
    const { skipped } = reviewer.applyOperations(operations, {
      snapshot: reviewer.snapshot(),
      mode,
      undefinedReferences: "refuse",
    });
    expect(skipped).toEqual([]);
    if (mode === "tracked-changes") reviewer.acceptAll();
    expect(
      reviewer.getComments().map(({ anchoredText }) => anchoredText),
    ).toEqual(["ItemPriceWidget10Gadget20Prices exclude taxes."]);
  });
