/**
 * A batch that deletes tables and the paragraph closing the container after
 * them. An author's own pending table is withdrawn outright; one of the
 * document's stands, struck, until accepted. Either way the deletion of the
 * closing paragraph reads the document as it runs, so it leaves what deleting
 * the same blocks one at a time leaves.
 */
import { expect, test } from "bun:test";

import { FolioDocxReviewer } from "../ai-edits/headless";
import type { FolioAIEditOperation } from "../ai-edits/types";
import { prepareCanonicalDocxInput } from "../docx/canonicalSessionInput";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";

type Mode = "direct" | "tracked-changes";

const open = async (bytes: ArrayBuffer | Uint8Array, author: string) => {
  const input = (await prepareCanonicalDocxInput(bytes))
    .unwrap()
    .slice().buffer;
  return FolioDocxReviewer.fromBuffer(input, { author, session: "canonical" });
};

type ApplyOptions = {
  reviewer: FolioDocxReviewer;
  operations: readonly FolioAIEditOperation[];
  mode: Mode;
};
const apply = ({ reviewer, operations, mode }: ApplyOptions) => {
  expect(
    reviewer.applyOperations([...operations], {
      mode,
      undefinedReferences: "refuse",
    }).skipped,
  ).toEqual([]);
};

const texts = (reviewer: FolioDocxReviewer) =>
  reviewer.snapshot().blocks.map(({ text }) => text);

const blockWith = (reviewer: FolioDocxReviewer, text: string) => {
  const block = reviewer.snapshot().blocks.find((entry) => entry.text === text);
  if (block === undefined) throw new TypeError(`No block reads ${text}`);
  return block.id;
};

const closingBlock = (reviewer: FolioDocxReviewer) => {
  const block = reviewer.snapshot().blocks.at(-1);
  if (block === undefined) throw new TypeError("The document has blocks");
  return block.id;
};

const AUTHOR = "Author";

/** Where the paragraph and the tables before the closing one come from. */
const ORIGINS = ["document", "added"] as const;

for (const paragraph of ORIGINS)
  for (const table of ORIGINS)
    for (const tables of [1, 2])
      test(`a closing paragraph goes with ${tables} table(s), ${table}, after a paragraph, ${paragraph}`, async () => {
        const prepared = await open(
          await createDocx(fromMarkdown("Opening.\n\nClosing.")),
          AUTHOR,
        );
        apply({
          reviewer: prepared,
          mode: paragraph === "added" ? "tracked-changes" : "direct",
          operations: [
            {
              id: "before",
              type: "insertAfterBlock",
              blockId: blockWith(prepared, "Opening."),
              text: "Before.",
            },
          ],
        });
        for (let index = tables; index > 0; index -= 1)
          apply({
            reviewer: prepared,
            mode: table === "added" ? "tracked-changes" : "direct",
            operations: [
              {
                id: `table-${index}`,
                type: "insertTable",
                blockId: blockWith(prepared, "Before."),
                rows: [[`Cell ${index}`]],
              },
            ],
          });
        const bytes = await prepared.toBuffer();
        const accepted = async (
          run: (
            reviewer: FolioDocxReviewer,
            operations: readonly FolioAIEditOperation[],
          ) => void,
        ) => {
          const reviewer = await open(bytes, AUTHOR);
          run(reviewer, [
            ...Array.from({ length: tables }, (_, index) => ({
              id: `delete-table-${index + 1}`,
              type: "deleteTable" as const,
              blockId: blockWith(reviewer, `Cell ${index + 1}`),
            })),
            {
              id: "delete-closing",
              type: "deleteBlock",
              blockId: blockWith(reviewer, "Closing."),
            },
          ]);
          reviewer.acceptAll();
          return texts(reviewer);
        };
        const oneAtATime = await accepted((reviewer, operations) => {
          for (const operation of operations)
            apply({
              reviewer,
              operations: [operation],
              mode: "tracked-changes",
            });
        });
        expect(
          await accepted((reviewer, operations) => {
            apply({ reviewer, operations, mode: "tracked-changes" });
          }),
        ).toEqual(oneAtATime);
        // An added break before a table that still stands cannot be withdrawn
        // without running its words into the table: the closing paragraph
        // keeps its mark there.
        if (paragraph === "added" && table === "document") {
          expect(oneAtATime).toEqual(["Opening.", "Before.", ""]);
          return;
        }
        expect(oneAtATime).toEqual(["Opening.", "Before."]);
        expect(
          await accepted((reviewer, operations) => {
            apply({ reviewer, operations, mode: "direct" });
          }),
        ).toEqual(oneAtATime);
      });

for (const paragraph of ORIGINS)
  test(`an empty closing paragraph resolves alike in a batch and alone after a table, ${paragraph} paragraph before it`, async () => {
    const prepared = await open(
      await createDocx(fromMarkdown("Opening.\n\nClosing.")),
      AUTHOR,
    );
    const step = (mode: Mode, operation: FolioAIEditOperation) =>
      apply({ reviewer: prepared, mode, operations: [operation] });
    step(paragraph === "added" ? "tracked-changes" : "direct", {
      id: "before",
      type: "insertAfterBlock",
      blockId: blockWith(prepared, "Opening."),
      text: "Before.",
    });
    step("direct", {
      id: "empty",
      type: "replaceBlock",
      blockId: blockWith(prepared, "Closing."),
      text: "",
    });
    for (const origin of ORIGINS) {
      const source = await open(await prepared.toBuffer(), AUTHOR);
      apply({
        reviewer: source,
        mode: origin === "added" ? "tracked-changes" : "direct",
        operations: [
          {
            id: "table",
            type: "insertTable",
            blockId: blockWith(source, "Before."),
            rows: [["Cell"]],
          },
        ],
      });
      const bytes = await source.toBuffer();
      const run = async (batched: boolean) => {
        const reviewer = await open(bytes, AUTHOR);
        const operations: FolioAIEditOperation[] = [
          {
            id: "delete-table",
            type: "deleteTable",
            blockId: blockWith(reviewer, "Cell"),
          },
          {
            id: "delete-closing",
            type: "deleteBlock",
            blockId: closingBlock(reviewer),
          },
        ];
        const skipped = (
          batched ? [operations] : operations.map((one) => [one])
        )
          .flatMap(
            (group) =>
              reviewer.applyOperations(group, {
                mode: "tracked-changes",
                undefinedReferences: "refuse",
              }).skipped,
          )
          .map(({ id, reason }) => ({ id, reason }));
        reviewer.acceptAll();
        return { skipped, texts: texts(reviewer) };
      };
      expect(await run(true)).toEqual(await run(false));
    }
  });

test("a closing paragraph joins past a paragraph an earlier deletion takes whole", async () => {
  const prepared = await open(
    await createDocx(fromMarkdown("Opening.\n\nGone.\n\nClosing.")),
    AUTHOR,
  );
  const steps: FolioAIEditOperation[] = [
    {
      id: "delete",
      type: "deleteBlock",
      blockId: blockWith(prepared, "Gone."),
    },
    {
      id: "table",
      type: "insertTable",
      blockId: blockWith(prepared, "Closing."),
      position: "before",
      rows: [["Cell"]],
    },
  ];
  for (const operation of steps)
    apply({
      reviewer: prepared,
      mode: "tracked-changes",
      operations: [operation],
    });
  const bytes = await prepared.toBuffer();
  const run = async (batched: boolean) => {
    const reviewer = await open(bytes, AUTHOR);
    const operations: FolioAIEditOperation[] = [
      {
        id: "delete-table",
        type: "deleteTable",
        blockId: blockWith(reviewer, "Cell"),
      },
      {
        id: "delete-closing",
        type: "deleteBlock",
        blockId: blockWith(reviewer, "Closing."),
      },
    ];
    for (const group of batched ? [operations] : operations.map((one) => [one]))
      apply({ reviewer, mode: "tracked-changes", operations: group });
    reviewer.acceptAll();
    return texts(reviewer);
  };
  expect(await run(false)).toEqual(["Opening."]);
  expect(await run(true)).toEqual(["Opening."]);
});
