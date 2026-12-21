/**
 * Operation batch benchmark: one batch of many mixed edits through the public
 * reviewer.
 *
 * A review or a template pass sends its edits as one batch, so the cost of
 * planning and applying them together is what a caller waits for. Opening the
 * document is setup; only applying the batch is measured.
 */
import { withCodSpeed } from "@codspeed/tinybench-plugin";
import { Bench } from "tinybench";

import { fromMarkdown } from "@stll/folio-core/markdown";
import {
  createDocx,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
  FolioDocxReviewer,
} from "@stll/folio-core/server";

const PARAGRAPHS = 300;
const MODES = [
  "direct",
  "tracked-changes",
] as const satisfies readonly FolioDocumentOperationMode[];

type Block = { id: string; text: string };

/** Five edits of one paragraph, in turn over the document. */
const FIRST_EDITS = [
  ({ id }) => ({
    type: "replaceInBlock",
    blockId: id,
    find: "deliver",
    replace: "supply",
  }),
  ({ id }) => ({ type: "insertAfterBlock", blockId: id, text: "Added." }),
  ({ id }) => ({
    type: "commentOnBlock",
    blockId: id,
    comment: { text: "Check this." },
  }),
  ({ id }) => ({
    type: "insertBeforeBlock",
    blockId: id,
    text: "Added before.",
  }),
  ({ id }) => ({
    type: "setBlockParagraphProperties",
    blockId: id,
    properties: { alignment: "center" },
  }),
] as const satisfies readonly ((block: Block) => Edit)[];
/** Five more for the paragraph after it, whose next paragraph stays unedited. */
const SECOND_EDITS = [
  ({ id }) => ({ type: "mergeBlockWithNext", blockId: id, separator: " " }),
  ({ id }) => ({
    type: "replaceBlock",
    blockId: id,
    text: "The buyer shall pay the price on delivery.",
  }),
  ({ id }) => ({ type: "deleteBlock", blockId: id }),
  ({ id, text }) => ({
    type: "splitBlock",
    blockId: id,
    offset: text.indexOf(" shall"),
    separator: " ",
  }),
  ({ id }) => ({
    type: "replaceInBlock",
    blockId: id,
    find: "on time",
    replace: "within ten days",
  }),
] as const satisfies readonly ((block: Block) => Edit)[];

type WithoutId<T> = T extends unknown ? Omit<T, "id"> : never;
type Edit = WithoutId<FolioDocumentOperation>;

/** Two edits for every three paragraphs, so no edit reaches another's text. */
const editsFor = (blocks: readonly Block[]): FolioDocumentOperation[] => {
  const operations: FolioDocumentOperation[] = [];
  for (let index = 0; index + 2 < blocks.length; index += 3) {
    const turn = (index / 3) % FIRST_EDITS.length;
    for (const [offset, edits] of [FIRST_EDITS, SECOND_EDITS].entries()) {
      const block = blocks[index + offset];
      const edit = edits[turn];
      if (block === undefined || edit === undefined)
        throw new Error("The batch fixture lost a paragraph");
      operations.push({ ...edit(block), id: `edit-${operations.length}` });
    }
  }
  return operations;
};

export async function operationBatchBench(): Promise<Bench> {
  const bench = withCodSpeed(
    new Bench({ iterations: 5, time: 0, warmup: true, warmupIterations: 1 }),
  );
  const markdown = Array.from(
    { length: PARAGRAPHS },
    (_, index) =>
      `Clause ${String(index + 1)}. The supplier shall deliver the goods on time.`,
  ).join("\n\n");
  const bytes = await createDocx(fromMarkdown(markdown));

  for (const mode of MODES) {
    const open = () => FolioDocxReviewer.fromBuffer(bytes.slice(0));
    let reviewer = await open();
    const operations = editsFor(reviewer.snapshot().blocks);
    const apply = () =>
      reviewer.applyDocumentOperations(
        { version: 1, mode, operations },
        { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
      );
    const { skipped } = apply();
    if (skipped.length > 0)
      throw new Error(
        `The batch fixture must apply whole: ${JSON.stringify(skipped.slice(0, 3))}`,
      );
    bench.add(
      `apply batch · ${mode} · ${String(operations.length)} edits · ${String(PARAGRAPHS)} paragraphs`,
      () => {
        apply();
      },
      {
        beforeEach: async () => {
          reviewer = await open();
        },
      },
    );
  }

  return bench;
}
