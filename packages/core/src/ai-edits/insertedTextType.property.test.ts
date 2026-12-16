/**
 * Text inserted beside a paragraph reads on in the type that paragraph sets
 * its words in, though its style states another.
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
import type { Paragraph, Run, TextFormatting } from "../types/document";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const TYPE: fc.Arbitrary<TextFormatting> = fc.record(
  {
    fontFamily: fc.constantFrom(
      { ascii: "Arial", hAnsi: "Arial" },
      { ascii: "Georgia", hAnsi: "Georgia", cs: "Georgia" },
    ),
    fontSize: fc.constantFrom(18, 23),
    color: fc.constantFrom({ rgb: "1F3864" }, { rgb: "C00000" }),
    language: fc.constantFrom({ val: "cs-CZ" }, { val: "pl-PL" }),
  },
  { requiredKeys: [] },
);

const run = (text: string, formatting: TextFormatting): Run => ({
  type: "run",
  content: [{ type: "text", text }],
  ...(Object.keys(formatting).length === 0 ? {} : { formatting }),
});

const packageWith = (content: Paragraph["content"]): Promise<ArrayBuffer> => {
  const template = createEmptyDocument();
  return createDocx({
    ...template,
    package: {
      ...template.package,
      document: {
        ...template.package.document,
        content: [
          { type: "paragraph", paraId: "00000001", content },
          { type: "paragraph", paraId: "00000002", content: [] },
        ],
      },
    },
  });
};

const ADDED = "Added";

/** The formatting of the runs holding the inserted words, as saved. */
const insertedFormatting = async (
  source: ArrayBuffer,
  mode: "direct" | "tracked-changes",
  operation: { text: string; styleId?: string; inheritFormatting?: boolean },
): Promise<(TextFormatting | undefined)[]> => {
  const reviewer = await FolioDocxReviewer.fromBuffer(source, {
    author: "Reviewer",
  });
  const { skipped } = reviewer.applyDocumentOperations(
    {
      version: 1,
      mode,
      operations: [
        {
          id: "1",
          type: "insertAfterBlock",
          blockId: "00000001",
          ...operation,
        },
      ],
    },
    { undefinedReferences: "refuse" },
  );
  expect(skipped).toStrictEqual([]);
  const { document } = (await parseDocx(await reviewer.toBuffer())).package;
  const formatting: (TextFormatting | undefined)[] = [];
  for (const block of document.content)
    if (block.type === "paragraph")
      visitParagraphRuns(block, (candidate) => {
        if (
          candidate.content.some(
            (content) =>
              content.type === "text" && content.text.startsWith(ADDED),
          )
        )
          formatting.push(candidate.formatting);
      });
  return formatting;
};

const typeOf = ({
  fontFamily,
  fontSize,
  color,
  language,
}: TextFormatting = {}) => ({ fontFamily, fontSize, color, language });

const MODE = fc.constantFrom("direct" as const, "tracked-changes" as const);

test(
  "inserted text is set in the type of the paragraph it copies",
  async () => {
    await assertProperty(
      fc.asyncProperty(TYPE, MODE, async (type, mode) => {
        const source = await packageWith([
          run("The fee ", type),
          run("is due", { ...type, bold: true }),
          run(" today.", type),
        ]);
        const [added, ...others] = await insertedFormatting(source, mode, {
          text: ADDED,
        });
        expect(others).toStrictEqual([]);
        expect(typeOf(added)).toStrictEqual(typeOf(type));
        expect(added?.bold).toBeUndefined();
      }),
      { id: "inserted text takes its neighbour's type", numRuns: 40 },
    );
  },
  propertyTestTimeout(60_000),
);

const ARIAL = { fontFamily: { ascii: "Arial" }, fontSize: 18 };

test("what the paragraph's words do not share is not taken", async () => {
  const source = await packageWith([
    run("One ", ARIAL),
    run("two", { ...ARIAL, fontSize: 40 }),
  ]);
  const [added] = await insertedFormatting(source, "direct", { text: ADDED });
  expect(typeOf(added)).toStrictEqual(typeOf({ fontFamily: ARIAL.fontFamily }));
});

test("struck words do not count", async () => {
  const source = await packageWith([
    run("One", ARIAL),
    {
      type: "deletion",
      info: { id: 7, author: "A", date: "2026-01-02T03:04:05Z" },
      content: [run(" two", { fontSize: 40 })],
    },
  ]);
  const [added] = await insertedFormatting(source, "direct", { text: ADDED });
  expect(typeOf(added)).toStrictEqual(typeOf(ARIAL));
});

test.each([{ inheritFormatting: false }, { styleId: "Normal" }])(
  "%j leaves the text to its style",
  async (stated) => {
    const source = await packageWith([run("One", ARIAL)]);
    const [added] = await insertedFormatting(source, "direct", {
      text: ADDED,
      ...stated,
    });
    expect(typeOf(added)).toStrictEqual(typeOf());
  },
);

test("only the paragraph that takes the formatting takes the type", async () => {
  const source = await packageWith([run("One", ARIAL)]);
  const [first, second] = await insertedFormatting(source, "direct", {
    text: `${ADDED} one\n${ADDED} two`,
  });
  expect(typeOf(first)).toStrictEqual(typeOf(ARIAL));
  expect(typeOf(second)).toStrictEqual(typeOf());
});
