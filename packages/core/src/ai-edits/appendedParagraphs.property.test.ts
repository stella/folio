/**
 * Paragraphs added one edit at a time to the end of a document: each goes
 * after the last one, which the edit before it may have given a pending
 * change. What is refused loses nothing, and what lands can be taken back.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { visitParagraphRuns } from "../docx/paragraphTraversal";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const sourcePackage = (): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return createDocx({
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: ["One.", "Two."].map((text, index) => ({
          type: "paragraph" as const,
          paraId: `0000000${index + 1}`,
          formatting: {
            alignment: index === 0 ? ("left" as const) : ("right" as const),
          },
          content: [
            { type: "run" as const, content: [{ type: "text", text }] },
          ],
        })),
      },
    },
  });
};

/** Every paragraph's words and alignment, as the saved file holds them. */
const shape = async (reviewer: FolioDocxReviewer) => {
  const { document } = (await parseDocx(await reviewer.toBuffer())).package;
  return document.content.map((block) => {
    if (block.type !== "paragraph") return [block.type];
    const words: string[] = [];
    visitParagraphRuns(block, ({ content }) => {
      for (const item of content)
        if (item.type === "text") words.push(item.text);
    });
    return [words.join(""), block.formatting?.alignment];
  });
};

/** No alignment of its own copies the last paragraph's. */
const ALIGNMENTS = fc.array(
  fc.constantFrom(undefined, "center" as const, "both" as const),
  { minLength: 1, maxLength: 4 },
);

type Append = {
  text: string;
  alignment: "center" | "both" | undefined;
};

const append = (
  reviewer: FolioDocxReviewer,
  { text, alignment }: Append,
  mode: "direct" | "tracked-changes",
) =>
  reviewer.applyDocumentOperations(
    {
      version: 1,
      mode,
      operations: [
        {
          id: "1",
          type: "insertAfterBlock",
          blockId: reviewer.getContent().at(-1)?.id ?? "",
          text,
          ...(alignment === undefined ? {} : { alignment }),
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );

const changeIds = (reviewer: FolioDocxReviewer) =>
  reviewer.getChanges().map(({ id }) => id);

test(
  "a paragraph that copies the last one always lands, and each can be taken back",
  async () => {
    const source = await sourcePackage();
    await assertProperty(
      fc.asyncProperty(ALIGNMENTS, async (alignments) => {
        const [tracked, direct] = await Promise.all(
          ["Reviewer", "Reviewer"].map((author) =>
            FolioDocxReviewer.fromBuffer(source, { author }),
          ),
        );
        if (!tracked || !direct) throw new TypeError("Two reviewers open.");
        const original = await shape(tracked);
        for (const [index, alignment] of alignments.entries()) {
          const added = { text: `Added ${index}.`, alignment };
          const before = tracked.fork();
          const held = new Set(changeIds(tracked));
          const { skipped } = append(tracked, added, "tracked-changes");
          if (skipped.length > 0) {
            expect(alignment).toBeDefined();
            expect(skipped.map(({ reason }) => reason)).toStrictEqual([
              "pendingParagraphPropertyChange",
            ]);
            continue;
          }
          expect(append(direct, added, "direct").skipped).toStrictEqual([]);
          const undone = tracked.fork();
          undone.rejectChanges(
            changeIds(tracked).filter((id) => !held.has(id)),
          );
          // oxlint-disable-next-line no-await-in-loop -- each edit follows the one before
          expect(await shape(undone)).toStrictEqual(await shape(before));
        }
        const accepted = tracked.fork();
        accepted.acceptAll();
        expect(await shape(accepted)).toStrictEqual(await shape(direct));
        tracked.rejectAll();
        expect(await shape(tracked)).toStrictEqual(original);
      }),
      { id: "paragraphs appended one edit at a time", numRuns: 30 },
    );
  },
  propertyTestTimeout(60_000),
);
