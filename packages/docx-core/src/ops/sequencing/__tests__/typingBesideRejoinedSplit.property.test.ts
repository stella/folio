import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../../test/arbitraryValue";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../../test/property-testing";
import type { Document } from "../../../model/document";
import { storyBody, storyParagraphs } from "../../blocks";
import {
  compileEditorIntent,
  createEditorIntentIdAllocator,
  type EditorIntent,
} from "../../editorIntent";
import { equalForStaleness } from "../../equality";
import { formatParaId } from "../../idLease";
import { paragraphLength } from "../../offsets";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "../../types";
import { applyBatch } from "../applyBatch";
import type { DocumentBatch } from "../envelope";
import { transformBatch } from "../transform";
import { canonicalBase } from "./canonicalEdits";

/*
 * Undoing a paragraph split joins the records the split cut. Content another
 * peer inserts into either half meanwhile takes the same place among the
 * runs whichever of the two applies first.
 */

const PARAGRAPHS = {
  plain: formatParaId(0x1000_0001),
  cell: formatParaId(0x2000_0000),
  listed: formatParaId(0x1000_0010),
} as const;

const scenario = fc.record({
  paragraph: fc.constantFrom(...Object.values(PARAGRAPHS)),
  split: fc.nat({ max: 20 }),
  half: fc.constantFrom("first" as const, "second" as const),
  /** The place in the half, counted from the split. */
  distance: fc.nat({ max: 3 }),
  kind: fc.constantFrom("type" as const, "tab" as const, "content" as const),
  bold: fc.boolean(),
});

type Scenario = ArbitraryValue<typeof scenario>;

const halvesOf = (document: Document) =>
  storyParagraphs(storyBody(document, OP_STORIES.MAIN)).map(
    ({ paragraph }) => paragraph,
  );

const compiled = (
  document: Document,
  intent: EditorIntent,
): readonly DocumentOp[] => {
  const { newIds } = createEditorIntentIdAllocator()(document, intent).unwrap();
  return compileEditorIntent(document, {
    intent,
    mode: { type: "editing", newIds },
  }).unwrap().ops;
};

const batchOf = (opId: string, ops: readonly DocumentOp[]): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId,
  baseRev: 0,
  ops,
});

/** `first` sequenced, then `second` rebased over it; undefined when refused. */
const inOrder = (
  base: Document,
  first: DocumentBatch,
  second: DocumentBatch,
  order: "before" | "after",
): Document | undefined => {
  const applied = applyBatch(base, first.ops).unwrap();
  const rebased = transformBatch(
    second,
    [{ ...first, revision: 1, effects: applied.effects }],
    { order },
  );
  if (rebased.isErr()) return undefined;
  const after = applyBatch(applied.document, rebased.value.ops);
  return after.isErr() ? undefined : after.value.document;
};

type Compared = "commutes" | "refused";

const compare = (picked: Scenario): { seam: boolean; outcome: Compared } => {
  const base = canonicalBase();
  const whole = halvesOf(base).find(
    ({ paraId }) => paraId === picked.paragraph,
  );
  if (whole === undefined) throw new Error("The paragraph is in the base.");
  // Strictly inside the paragraph, so the split cuts its run.
  const cut = 1 + (picked.split % (paragraphLength(whole) - 1));
  const split = applyBatch(
    base,
    compiled(base, {
      type: "splitParagraph",
      at: {
        story: OP_STORIES.MAIN,
        blockId: picked.paragraph,
        offset: cut,
      },
      newBlockId: "0000A001",
    }),
  ).unwrap();
  const undo = split.inverse;
  const join = undo.find((op) => op.type === DOCUMENT_OP_TYPES.JOIN_BLOCKS);
  if (join === undefined) throw new Error("Undoing a split joins its halves.");
  const target = halvesOf(split.document).find(
    ({ paraId }) =>
      paraId === (picked.half === "first" ? join.blockId : join.nextBlockId),
  );
  if (target?.paraId === undefined) throw new Error("Both halves are there.");
  const length = paragraphLength(target);
  const distance = Math.min(picked.distance, length);
  const at = {
    story: OP_STORIES.MAIN,
    blockId: target.paraId,
    offset: picked.half === "first" ? length - distance : distance,
  };
  const inserted = ((): readonly DocumentOp[] => {
    switch (picked.kind) {
      case "type":
        return compiled(split.document, {
          type: "replaceText",
          from: at,
          to: at,
          text: "xy",
        });
      case "tab":
        return compiled(split.document, {
          type: "insertAtom",
          from: at,
          to: at,
          atom: { type: "tab" },
        });
      // Content put in with no seam joins of its own.
      case "content":
        return [
          {
            type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
            at: { ...at, zeroWidthBefore: 0 },
            slice: {
              openStart: 0,
              openEnd: 0,
              content: [
                {
                  type: "run",
                  ...(picked.bold ? { formatting: { bold: true } } : {}),
                  content: [{ type: "text", text: "xy" }],
                },
              ],
            },
            newIds: { revision: [], control: [] },
          },
        ];
      default:
        return picked.kind satisfies never;
    }
  })();
  const typing = batchOf("typing", inserted);
  const undoing = batchOf("undo", undo);
  const typedFirst = inOrder(split.document, typing, undoing, "after");
  const undoneFirst = inOrder(split.document, undoing, typing, "before");
  const seam = distance === 0;
  // The join merges exactly the records it names: a run of other formatting
  // at the seam refuses it.
  if (typedFirst === undefined || undoneFirst === undefined)
    return { seam, outcome: "refused" };
  expect(
    equalForStaleness(typedFirst, undoneFirst)
      ? undefined
      : {
          typedFirst: typedFirst.package.document.content,
          undoneFirst: undoneFirst.package.document.content,
        },
  ).toBeUndefined();
  return { seam, outcome: "commutes" };
};

describe("typing beside the undo of a paragraph split", () => {
  test(
    "leaves the same runs in either order",
    async () => {
      await assertProperty(
        fc.property(scenario, (picked) => {
          const { seam, outcome } = compare(picked);
          if (outcome === "commutes") return;
          expect(seam).toBe(true);
          expect(picked.kind).not.toBe("type");
        }),
        { id: "typing beside a rejoined paragraph split", numRuns: 200 },
      );
    },
    propertyTestTimeout(60_000),
  );

  test.each(["first", "second"] as const)(
    "text typed at the seam of the %s half joins the runs around it",
    (half) => {
      for (const kind of ["type", "content"] as const)
        expect(
          compare({
            paragraph: PARAGRAPHS.cell,
            split: 0,
            half,
            distance: 0,
            kind,
            bold: false,
          }),
        ).toEqual({ seam: true, outcome: "commutes" });
    },
  );
});
