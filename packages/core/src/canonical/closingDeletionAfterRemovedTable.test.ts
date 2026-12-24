/**
 * A batch that deletes tables and the paragraph closing the container after
 * them. An author's own pending table is withdrawn outright; one of the
 * document's stands, struck, until accepted. Either way the deletion of the
 * closing paragraph reads the document as it runs, so it leaves what deleting
 * the same blocks one at a time leaves.
 */
import { expect, test } from "bun:test";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";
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
      snapshot: reviewer.snapshot(),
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

/** When the table and the paragraph after it are deleted: the rest in a batch. */
const BETWEEN_GOES = [
  "before the batch",
  "in the batch",
  "in the batch after the table",
] as const;

type Between = {
  paragraph: (typeof ORIGINS)[number];
  table: (typeof ORIGINS)[number];
  between: (typeof ORIGINS)[number];
  goes: (typeof BETWEEN_GOES)[number];
  closing: "Closing." | "";
  deletesRows: boolean;
};

/** What stands after the table, and whether its rows are deleted one by one. */
const AFTER_TABLE = [
  { between: "document", closing: "Closing.", deletesRows: false },
  { between: "document", closing: "Closing.", deletesRows: true },
  { between: "document", closing: "", deletesRows: false },
  { between: "added", closing: "Closing.", deletesRows: false },
  { between: "added", closing: "", deletesRows: false },
] as const satisfies readonly Partial<Between>[];

/** Opening, Before, a table, Between and Closing, and the deletions to make. */
const pastBetween = async ({
  paragraph,
  table,
  between,
  goes,
  closing,
  deletesRows,
}: Between) => {
  const prepared = await open(
    await createDocx(fromMarkdown("Opening.\n\nClosing.")),
    AUTHOR,
  );
  apply({
    reviewer: prepared,
    mode: between === "added" ? "tracked-changes" : "direct",
    operations: [
      {
        id: "between",
        type: "insertAfterBlock",
        blockId: blockWith(prepared, "Opening."),
        text: "Between.",
      },
    ],
  });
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
  apply({
    reviewer: prepared,
    mode: table === "added" ? "tracked-changes" : "direct",
    operations: [
      {
        id: "table",
        type: "insertTable",
        blockId: blockWith(prepared, "Before."),
        rows: [["Cell 1"], ["Cell 2"]],
      },
    ],
  });
  const closingId = blockWith(prepared, "Closing.");
  if (closing === "")
    apply({
      reviewer: prepared,
      mode: "direct",
      operations: [
        { id: "empty", type: "replaceBlock", blockId: closingId, text: "" },
      ],
    });
  const betweenGoes: FolioAIEditOperation[] = [
    {
      id: "delete-between",
      type: "deleteBlock",
      blockId: blockWith(prepared, "Between."),
    },
  ];
  const tableGoes = ["Cell 1", "Cell 2"]
    .slice(0, deletesRows ? 2 : 1)
    .map((text, index): FolioAIEditOperation => ({
      id: `delete-table-${index}`,
      type: deletesRows ? "deleteTableRow" : "deleteTable",
      blockId: blockWith(prepared, text),
    }));
  const inBatch = {
    "before the batch": { before: betweenGoes, batch: tableGoes },
    "in the batch": { before: [], batch: [...tableGoes, ...betweenGoes] },
    "in the batch after the table": { before: tableGoes, batch: betweenGoes },
  }[goes];
  if (inBatch.before.length > 0)
    apply({
      reviewer: prepared,
      mode: "tracked-changes",
      operations: inBatch.before,
    });
  const bytes = await prepared.toBuffer();
  const operations: FolioAIEditOperation[] = [
    ...inBatch.batch,
    { id: "delete-closing", type: "deleteBlock", blockId: closingId },
  ];
  return { bytes, operations };
};

for (const paragraph of ORIGINS)
  for (const table of ORIGINS)
    for (const goes of BETWEEN_GOES)
      for (const { between, closing, deletesRows } of AFTER_TABLE)
        test(`a ${closing === "" ? "blank " : ""}closing paragraph goes with a table, ${table}, its ${deletesRows ? "rows" : "whole"} deleted, past a paragraph, ${between}, deleted ${goes}, after a paragraph, ${paragraph}`, async () => {
          const { bytes, operations } = await pastBetween({
            paragraph,
            table,
            between,
            goes,
            closing,
            deletesRows,
          });
          // An added break before a table that still stands is not retired.
          const breakStays = paragraph === "added" && table === "document";
          const recordsNothing = breakStays && closing === "";
          const run = async (
            mode: Mode,
            groups: readonly (readonly FolioAIEditOperation[])[],
          ) => {
            const reviewer = await open(bytes, AUTHOR);
            const skipped = groups.flatMap(
              (group) =>
                reviewer.applyOperations([...group], {
                  snapshot: reviewer.snapshot(),
                  mode,
                  undefinedReferences: "refuse",
                }).skipped,
            );
            return { reviewer, skipped };
          };
          const edited = async (...args: Parameters<typeof run>) => {
            const [mode] = args;
            const { reviewer, skipped } = await run(...args);
            expect(skipped.map(({ id, reason }) => [id, reason])).toEqual(
              mode === "tracked-changes" && recordsNothing
                ? [["delete-closing", "noopOperation"]]
                : [],
            );
            return reviewer;
          };
          const single = operations.map((operation) => [operation]);
          // Listed the other way round, the closing paragraph goes while the
          // table before it stands: what that leaves is what separate calls
          // in that order leave.
          const backwards = operations.toReversed();
          const expectBackwardsAlike = async (mode: Mode) => {
            const { reviewer: batched, skipped } = await run(mode, [backwards]);
            const replayed = await open(bytes, AUTHOR);
            const { outcomes } = replayInListedOrder({
              target: replayed,
              operations: backwards,
              mode,
              read: () => undefined,
            });
            expect(skipped.map(({ id, reason }) => [id, reason])).toEqual(
              outcomes.flatMap((outcome) =>
                outcome.status === "skipped"
                  ? [[outcome.id, outcome.reason]]
                  : [],
              ),
            );
            expect(texts(batched)).toEqual(texts(replayed));
            batched.acceptAll();
            replayed.acceptAll();
            expect(texts(batched)).toEqual(texts(replayed));
          };
          await expectBackwardsAlike("tracked-changes");
          const remains = breakStays
            ? ["Opening.", "Before.", ""]
            : ["Opening.", "Before."];
          for (const groups of [[operations], single]) {
            const reviewer = await edited("tracked-changes", groups);
            reviewer.acceptAll();
            expect(texts(reviewer)).toEqual(remains);
          }
          // Each record accepted once, in either order: the closing
          // paragraph's waits for the table's.
          for (const lastFirst of [false, true]) {
            const reviewer = await edited("tracked-changes", [operations]);
            const changes = reviewer.getChanges();
            for (const change of lastFirst ? changes.toReversed() : changes)
              expect(reviewer.acceptChange(change)).toBe(true);
            expect(reviewer.getChanges()).toEqual([]);
            expect(texts(reviewer)).toEqual(remains);
          }
          const rejected = await edited("tracked-changes", [operations]);
          const untouched = await open(bytes, AUTHOR);
          rejected.rejectAll();
          untouched.rejectAll();
          expect(texts(rejected)).toEqual(texts(untouched));
          // Applied directly, what an earlier tracked deletion holds stands.
          if (goes !== "in the batch") return;
          await expectBackwardsAlike("direct");
          for (const groups of [[operations], single])
            expect(texts(await edited("direct", groups))).toEqual([
              "Opening.",
              "Before.",
            ]);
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
                snapshot: reviewer.snapshot(),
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
