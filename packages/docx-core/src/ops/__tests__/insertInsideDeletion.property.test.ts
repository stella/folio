/**
 * Text typed inside tracked-removed text and the same text inserted as one
 * closed run are one edit: both cut the deletion and stand between its
 * pieces, tracked or direct.
 */
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type {
  Document,
  ParagraphContent,
  TextFormatting,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
} from "../types";

setDefaultTimeout(propertyTestTimeout(30_000));

const BLOCK_ID = "00000001";
const OTHER = { author: "Other", date: "2026-01-01T00:00:00Z" };
const STAMP = { id: 50, author: "Reviewer", date: "2026-05-06T07:08:09Z" };
const NEW_IDS = { revision: [60, 61, 62, 63, 64, 65] };

const FORMATTINGS = [
  undefined,
  { bold: true },
  { italic: true },
] as const satisfies readonly (TextFormatting | undefined)[];

const run = (
  text: string,
  formatting: TextFormatting | undefined,
): ParagraphContent =>
  formatting === undefined
    ? { type: "run", content: [{ type: "text", text }] }
    : { type: "run", formatting, content: [{ type: "text", text }] };

const SHAPES = {
  plain: "plain",
  insideInsertion: "insideInsertion",
} as const;

const textArbitrary = (maxLength: number) =>
  fc.string({ unit: fc.constantFrom("a", "b", "c"), minLength: 1, maxLength });

const runsArbitrary = fc.array(
  fc.record({
    text: textArbitrary(4),
    formatting: fc.constantFrom(...FORMATTINGS),
  }),
  { minLength: 1, maxLength: 3 },
);

const caseArbitrary = fc.record({
  before: textArbitrary(3),
  removed: runsArbitrary,
  after: textArbitrary(3),
  shape: fc.constantFrom(...Object.values(SHAPES)),
  text: textArbitrary(3),
  formatting: fc.constantFrom(...FORMATTINGS),
  tracked: fc.boolean(),
  pick: fc.nat(),
});

test("typing inside tracked-removed text inserts what one closed run inserts", async () => {
  await assertProperty(
    fc.property(
      caseArbitrary,
      ({ before, removed, after, shape, text, formatting, tracked, pick }) => {
        const removedWidth = removed.reduce(
          (sum, { text: piece }) => sum + piece.length,
          0,
        );
        fc.pre(removedWidth >= 2);
        const deletion: ParagraphContent = {
          type: "deletion",
          info: { id: 5, ...OTHER },
          content: removed.map((piece) => run(piece.text, piece.formatting)),
        };
        const content =
          shape === SHAPES.plain
            ? [run(before, undefined), deletion, run(after, undefined)]
            : [
                {
                  type: "insertion" as const,
                  info: { id: 4, ...OTHER },
                  content: [
                    run(before, undefined),
                    deletion,
                    run(after, undefined),
                  ],
                },
              ];
        const document: Document = {
          package: {
            document: {
              content: [{ type: "paragraph", paraId: BLOCK_ID, content }],
            },
          },
        };
        // Strictly between two characters of the removed text.
        const offset = before.length + 1 + (pick % (removedWidth - 1));
        const at = { story: OP_STORIES.MAIN, blockId: BLOCK_ID, offset };
        const stamped = tracked
          ? { revision: STAMP, newIds: NEW_IDS }
          : { newIds: NEW_IDS };
        const typed: DocumentOp = {
          type: DOCUMENT_OP_TYPES.INSERT_TEXT,
          at,
          text,
          runProps: formatting ?? INHERIT_RUN_PROPS,
          ...stamped,
        };
        const pasted: DocumentOp = {
          type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
          at,
          slice: { content: [run(text, formatting)], openStart: 0, openEnd: 0 },
          ...stamped,
        };
        const typedResult = applyDocumentOp(document, typed);
        const pastedResult = applyDocumentOp(document, pasted);
        if (typedResult.isErr()) throw typedResult.error;
        if (pastedResult.isErr()) throw pastedResult.error;
        expect(contractViolation(typedResult.value.document)).toBeUndefined();
        expect(typedResult.value.document).toStrictEqual(
          pastedResult.value.document,
        );
        // Undoing the typed text joins the deletion's pieces again.
        const undone = applyDocumentOps(
          typedResult.value.document,
          typedResult.value.inverse,
        );
        if (undone.isErr()) throw undone.error;
        expect(undone.value.document).toStrictEqual(document);
      },
    ),
    {
      id: "typing inside tracked-removed text inserts what one closed run inserts",
      numRuns: 200,
    },
  );
});
