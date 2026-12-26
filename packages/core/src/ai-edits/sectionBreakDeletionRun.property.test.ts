/**
 * Paragraphs deleted one call at a time, up to the one that ends a section
 * right before a table or a content control. Once accepted, the document has
 * the sections the same calls leave when they apply directly (ECMA-376 Part 1
 * §17.6.18): a paragraph still pending deletion holds no break of its own.
 */
import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { BlockContent } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIEditApplyMode } from "./types";

const FOLLOWERS = ["table", "content control"] as const;
const OPENINGS = ["nothing", "table"] as const;
const REVIEWED_MODES = ["tracked-changes", "suggested"] as const;
const ENDING_WIDTH = 11_906;

type Case = {
  /** What stands before the first paragraph. */
  opening: (typeof OPENINGS)[number];
  follower: (typeof FOLLOWERS)[number];
  mode: (typeof REVIEWED_MODES)[number];
  /** For each paragraph before the last, whether it ends a section. */
  ends: boolean[];
  /** The first paragraph deleted; every later one goes too. */
  from: number;
};

const labelOf = (index: number) => `Clause ${String(index)}.`;

const contentControl: BlockContent = {
  type: "blockSdt",
  properties: { sdtType: "richText" },
  content: [
    {
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "text", text: "Inside." }] }],
    },
  ],
};

const fixture = async ({ opening, ends, follower }: Case) => {
  const labels = [...ends, true].map((_, index) => labelOf(index));
  const document = fromMarkdown(
    `${labels.join("\n\n")}\n\n| A |\n| --- |\n| B |\n\nAfter.`,
  );
  const { content } = document.package.document;
  for (const [index, endsSection] of [...ends, true].entries()) {
    const paragraph = content[index];
    if (paragraph?.type !== "paragraph")
      throw new TypeError("The fixture opens with its clauses");
    if (endsSection)
      paragraph.sectionProperties = {
        pageWidth: index === ends.length ? ENDING_WIDTH : 7000 + index,
        pageHeight: 16_838,
      };
  }
  const table = content[labels.length];
  if (table?.type !== "table")
    throw new TypeError("A table follows the fixture's clauses");
  if (follower === "content control") content[labels.length] = contentControl;
  if (opening === "table") content.unshift(structuredClone(table));
  return await createDocx(document);
};

const textOf = (value: unknown): string => {
  if (typeof value !== "object" || value === null) return "";
  if ("type" in value && value.type === "text" && "text" in value)
    return String(value.text);
  return "content" in value && Array.isArray(value.content)
    ? value.content.map(textOf).join("")
    : "";
};

const project = (reviewer: FolioDocxReviewer) =>
  reviewer.toDocument().package.document.content.map((block) =>
    block.type === "paragraph"
      ? {
          type: block.type,
          text: textOf(block),
          ends: block.sectionProperties?.pageWidth,
        }
      : { type: block.type },
  );

const deleteInTurn = async (
  bytes: ArrayBuffer,
  { ends, from }: Case,
  mode: FolioAIEditApplyMode,
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes, {
    author: "Reviewer",
    session: "canonical",
  });
  const original = project(reviewer);
  const skipped: string[] = [];
  for (let index = from; index <= ends.length; index += 1) {
    const snapshot = reviewer.snapshot();
    const blockId = snapshot.blocks.find(
      ({ text }) => text === labelOf(index),
    )?.id;
    if (blockId === undefined)
      throw new TypeError(`No ${labelOf(index)} before its deletion`);
    const result = reviewer.applyOperations(
      [{ id: `delete-${String(index)}`, type: "deleteBlock", blockId }],
      { snapshot, mode, undefinedReferences: "refuse" },
    );
    skipped.push(...result.skipped.map(({ id, reason }) => `${id}: ${reason}`));
  }
  return { reviewer, original, skipped };
};

const caseArbitrary: fc.Arbitrary<Case> = fc
  .record({
    opening: fc.constantFrom(...OPENINGS),
    follower: fc.constantFrom(...FOLLOWERS),
    mode: fc.constantFrom(...REVIEWED_MODES),
    ends: fc.array(fc.boolean(), { minLength: 0, maxLength: 4 }),
  })
  .chain(({ opening, follower, mode, ends }) =>
    fc.record({
      opening: fc.constant(opening),
      follower: fc.constant(follower),
      mode: fc.constant(mode),
      ends: fc.constant(ends),
      from: fc.integer({ min: 0, max: ends.length }),
    }),
  );

test(
  "a run of deletions before a table leaves the sections it leaves directly",
  async () => {
    await assertProperty(
      fc.property(caseArbitrary, async (drawn) => {
        const bytes = await fixture(drawn);
        const direct = await deleteInTurn(bytes, drawn, "direct");
        const pending = await deleteInTurn(bytes, drawn, drawn.mode);
        expect(pending.skipped).toEqual(direct.skipped);
        // A saved file holds no suggestions, so each resolution takes the
        // reviewer that made them.
        const resolved = async (resolution: "accept" | "reject") => {
          const { reviewer } = await deleteInTurn(bytes, drawn, drawn.mode);
          for (const { suggestionId } of reviewer.exportPendingSuggestions())
            expect(
              resolution === "accept"
                ? reviewer.acceptSuggestion(suggestionId)
                : reviewer.rejectSuggestion(suggestionId),
            ).toBe(true);
          if (resolution === "accept") reviewer.acceptAll();
          else reviewer.rejectAll();
          return project(
            await FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
              session: "canonical",
            }),
          );
        };
        expect(await resolved("reject")).toEqual(pending.original);
        expect(await resolved("accept")).toEqual(
          project(
            await FolioDocxReviewer.fromBuffer(
              await direct.reviewer.toBuffer(),
              { session: "canonical" },
            ),
          ),
        );
      }),
      {
        id: "a run of deletions before a table leaves the sections it leaves directly",
        numRuns: 60,
        examples: REVIEWED_MODES.flatMap((mode) =>
          FOLLOWERS.map((follower): [Case] => [
            {
              opening: "nothing",
              follower,
              mode,
              ends: [false, true],
              from: 1,
            },
          ]),
        ),
      },
    );
  },
  propertyTestTimeout(20_000),
);
