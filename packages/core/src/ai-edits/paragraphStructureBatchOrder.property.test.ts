/**
 * A batch of paragraph-structure operations (merges with and without the
 * merged paragraph's properties, splits, deletions, property sets) and
 * tables put before or after its paragraphs, over a small numbered document,
 * in every mode and after up to two earlier calls that left changes pending,
 * leaves what its operations leave one at a time, each its own call, in the
 * order the batch runs them: from the last paragraph back, with tables in a
 * gap ahead of the paragraph removal that would join the tables around that
 * gap. Tables in one gap go in one call, in batch order. Every operation the batch
 * applies applies alone too, every one it refuses for the document's state
 * is refused alone for the same reason, and the two save the same package,
 * up to revision and added paragraph ids and dates; with tables and changes
 * pending, once accepted and once rejected.
 *
 * A case opens and saves up to a dozen packages, a few hundred milliseconds
 * at most; the budget is 60 s for the stated runs, scaled by the nightly
 * factor.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import { paragraphNumberingReference } from "@stll/docx-core/model";
import { orderAddressingBeforeRemoval } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { paragraphNumberingFromSlots } from "../docx";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { Paragraph } from "../types/document";
import { FolioDocxReviewer } from "./headless";
import type { FolioAIBlockParagraphProperties } from "./types";

const TEXTS = [
  "# Terms",
  "Numbered clause one",
  "Unnumbered body text.",
  "Numbered clause two",
  "Closing words.",
] as const;
const IDS = [
  "412DDC7F",
  "3CEFFC83",
  "31617F9A",
  "5E88C024",
  "6A0C1D2E",
] as const;
const NUMBERED = new Set([1, 3]);
/** The paragraphs operations name; the closing one keeps the story's end. */
const TARGETS = [0, 1, 2, 3];

/**
 * A heading, two clauses numbered directly from instance 7 with body text
 * between, and a closing paragraph.
 */
const source = async (): Promise<ArrayBuffer> => {
  const document = fromMarkdown(TEXTS.join("\n\n"));
  document.package.numbering = {
    abstractNums: [
      {
        abstractNumId: 7,
        multiLevelType: "singleLevel",
        levels: [
          {
            ilvl: 0,
            start: 1,
            numFmt: "decimal",
            lvlText: "(%1)",
            suffix: "space",
            pPr: { indentLeft: 0, indentFirstLine: 0 },
          },
        ],
      },
    ],
    nums: [{ numId: 7, abstractNumId: 7 }],
  };
  for (const [index, block] of document.package.document.content.entries()) {
    const paragraph = block as Paragraph;
    paragraph.paraId = IDS[index] ?? panic("Expected a paragraph id");
    if (NUMBERED.has(index))
      paragraph.formatting = {
        ...paragraph.formatting,
        numPr: paragraphNumberingFromSlots({ numId: 7, ilvl: 0 }),
      };
  }
  return createDocx(document);
};

const PROPERTIES: readonly FolioAIBlockParagraphProperties[] = [
  { numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }) },
  { styleId: null, numbering: { kind: "levelOnly", ilvl: 1 } },
  { alignment: "center" },
  { styleId: "Heading1" },
];

type Properties = (typeof PROPERTIES)[number];

/** One operation on paragraph `block` (an index into `IDS`). */
type Step =
  | { type: "merge"; block: number; properties: Properties | undefined }
  | {
      type: "split";
      block: number;
      first: Properties | undefined;
      second: Properties | undefined;
    }
  | { type: "delete"; block: number }
  | { type: "properties"; block: number; properties: Properties }
  | { type: "table"; block: number; side: "before" | "after" };

type Case = {
  mode: FolioDocumentOperationMode;
  /** Operations of earlier calls, each its own, which the batch finds pending. */
  prior: readonly Step[];
  steps: readonly Step[];
};

const propertiesArbitrary = fc.constantFrom(...PROPERTIES);
const maybeProperties = fc.option(propertiesArbitrary, { nil: undefined });

const stepArbitrary = (block: number): fc.Arbitrary<Step> =>
  fc.oneof(
    fc.record({
      type: fc.constant("merge" as const),
      block: fc.constant(block),
      properties: maybeProperties,
    }),
    fc.record({
      type: fc.constant("split" as const),
      block: fc.constant(block),
      first: maybeProperties,
      second: maybeProperties,
    }),
    fc.record({
      type: fc.constant("delete" as const),
      block: fc.constant(block),
    }),
    fc.record({
      type: fc.constant("properties" as const),
      block: fc.constant(block),
      properties: propertiesArbitrary,
    }),
    tableArbitrary(block),
  );

/** A table put before or after paragraph `block`, the closing one included. */
const tableArbitrary = (block: number): fc.Arbitrary<Step> =>
  fc.record({
    type: fc.constant("table" as const),
    block: fc.constant(block),
    side: fc.constantFrom<("before" | "after")[]>("before", "after"),
  });

/**
 * Two or three operations on distinct paragraphs and up to two tables put
 * beside any paragraph, in any input order.
 */
const caseArbitrary: fc.Arbitrary<Case> = fc.record({
  mode: fc.constantFrom("direct", "tracked-changes", "suggested"),
  prior: fc.array(fc.constantFrom(...TARGETS).chain(stepArbitrary), {
    maxLength: 2,
  }),
  steps: fc
    .tuple(
      fc
        .shuffledSubarray(TARGETS, { minLength: 2, maxLength: 3 })
        .chain((blocks) => fc.tuple(...blocks.map(stepArbitrary))),
      fc.array(fc.nat({ max: IDS.length - 1 }).chain(tableArbitrary), {
        maxLength: 2,
      }),
    )
    .chain(([paragraphs, tables]) => {
      const all = [...paragraphs, ...tables];
      return fc.shuffledSubarray(all, {
        minLength: all.length,
        maxLength: all.length,
      });
    }),
});

const operationOf = (
  step: Step,
  index: number | `prior-${number}`,
): FolioDocumentOperation => {
  const id = `op-${index}`;
  const blockId = IDS[step.block] ?? panic("Expected a paragraph id");
  switch (step.type) {
    case "merge":
      return {
        id,
        type: "mergeBlockWithNext",
        blockId,
        separator: " ",
        ...(step.properties && { mergedParagraphProperties: step.properties }),
      };
    case "split":
      return {
        id,
        type: "splitBlock",
        blockId,
        offset: 3,
        ...(step.first && { firstParagraphProperties: step.first }),
        ...(step.second && { secondParagraphProperties: step.second }),
      };
    case "delete":
      return { id, type: "deleteBlock", blockId };
    case "properties":
      return {
        id,
        type: "setBlockParagraphProperties",
        blockId,
        properties: step.properties,
      };
    case "table":
      return {
        id,
        type: "insertTable",
        blockId,
        position: step.side,
        rows: [[`Cell ${String(index)}`, "Value"]],
      };
  }
};

/**
 * The saved body, revision ids and the ids of paragraphs the operations add
 * renumbered in order of appearance, no dates: both are minted in the order
 * operations run.
 */
const savedBody = async (reviewer: FolioDocxReviewer): Promise<string> => {
  const xml =
    (await (
      await ZipArchive.read(await reviewer.toBuffer())
    )
      .entry("word/document.xml")
      ?.text()) ?? panic("Expected word/document.xml");
  const renumbered = new Map<string, number>();
  for (const [, id] of xml.matchAll(/\bw:id="(\d+)"/gu))
    if (id !== undefined && !renumbered.has(id))
      renumbered.set(id, renumbered.size);
  const added = new Map<string, number>();
  // A join's property change names its revision by id too.
  return xml
    .replaceAll(/\sw:date="[^"]*"/gu, "")
    .replaceAll(
      /\b(w:id="|resolvesWith="\{&quot;version&quot;:\d+,&quot;value&quot;:)(\d+)/gu,
      (_, prefix: string, id: string) =>
        `${prefix}${renumbered.get(id) ?? "?"}`,
    )
    .replaceAll(/\bw14:paraId="(0000[0-9A-F]{4})"/gu, (_, id: string) => {
      if (!added.has(id)) added.set(id, added.size);
      return `w14:paraId="added-${String(added.get(id))}"`;
    });
};

type RunOptions = {
  mode: FolioDocumentOperationMode;
  batches: readonly (readonly FolioDocumentOperation[])[];
  /** Whether `body` holds the saved bodies once accepted and once rejected. */
  resolved?: boolean;
};

const reopened = async (reviewer: FolioDocxReviewer) =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
    author: "Reviewer",
    session: "canonical",
  });

/**
 * Apply each batch as its own call, each stamped a second after the last,
 * as separate calls are; what was applied and skipped, and the saved body.
 */
const run = async ({ mode, batches, resolved = false }: RunOptions) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
    author: "Reviewer",
    session: "canonical",
  });
  const applied: string[] = [];
  const skipped: string[] = [];
  for (const [index, operations] of batches.entries()) {
    const result = reviewer.applyDocumentOperations(
      { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
      {
        snapshot: reviewer.snapshot(),
        undefinedReferences: "refuse",
        revisionStamp: {
          date: new Date(Date.UTC(2026, 0, 2, 3, 4, index)).toISOString(),
          idSeed: 100 * (index + 1),
        },
      },
    );
    applied.push(...result.applied.map(({ id }) => id));
    skipped.push(...result.skipped.map(({ id, reason }) => `${id}: ${reason}`));
  }
  const blocks = reviewer.getContent().map(({ id, text }) => ({ id, text }));
  const insertedMarks = new Set(
    reviewer
      .getChanges({ type: "paragraphMarkInserted" })
      .map(({ blockId }) => blockId),
  );
  const deletedMarks = new Set(
    reviewer
      .getChanges({ type: "paragraphMarkDeleted" })
      .map(({ blockId }) => blockId),
  );
  if (!resolved)
    return {
      applied,
      skipped,
      blocks,
      deletedMarks,
      insertedMarks,
      body: await savedBody(reviewer),
    };
  const accepted = await reopened(reviewer);
  accepted.acceptAll();
  const rejected = await reopened(reviewer);
  rejected.rejectAll();
  const bodies = [await savedBody(accepted), await savedBody(rejected)];
  return {
    applied,
    skipped,
    blocks,
    deletedMarks,
    insertedMarks,
    body: bodies.join("\n"),
  };
};

/** Reasons only a batch has: two of its operations claim one place. */
const BATCH_ONLY_REASONS = new Set(["removedContent"]);

/**
 * Whether `skip` is the batch-only refusal of a merge retracting an inserted
 * break whose first half holds the property change of an applied merge from
 * the same batch (`pendingParagraphPropertyChange`).
 */
const isRetractedSplitWithBatchMergeRefusal = ({
  id,
  reason,
  steps,
  operations,
  insertedMarks,
  applied,
}: {
  id: string;
  reason: string;
  steps: readonly Step[];
  operations: readonly FolioDocumentOperation[];
  insertedMarks: ReadonlySet<string | null>;
  applied: readonly string[];
}): boolean => {
  if (reason !== "pendingParagraphPropertyChange") return false;
  const index = operations.findIndex((operation) => operation.id === id);
  const step = index < 0 ? undefined : steps[index];
  if (step?.type !== "merge") return false;
  const blockId = IDS[step.block];
  if (blockId === undefined || !insertedMarks.has(blockId)) return false;
  return steps.some(
    (other, otherIndex) =>
      otherIndex !== index &&
      other.type === "merge" &&
      other.block === step.block - 1 &&
      applied.includes(operations[otherIndex]?.id ?? ""),
  );
};

type RankOptions = {
  /** The blocks as the batch finds them. */
  blocks: readonly string[];
  /** The resolved gap each table lands in alone. */
  gaps: ReadonlyMap<Step, number>;
};

/**
 * Where an operation runs one at a time, from the last block back, as the
 * batch finds the blocks: a paragraph's own operation at its place; the
 * tables in one gap together, just after that gap's position so they run
 * before a paragraph removal at the same position. The position is the gap
 * the table actually takes alone. Paragraph operations keep an empty pending
 * deletion's physical position; tables explicitly put on its opposite sides
 * share one resolved gap.
 */
const rankOf = (step: Step, { blocks, gaps }: RankOptions): number => {
  const placeOf = (block: number) => blocks.indexOf(IDS[block] ?? "");
  const gap = gaps.get(step);
  if (gap === undefined) return placeOf(step.block);
  return gap + 0.25;
};

/**
 * The batch's operations alone, from the last paragraph back, the tables put
 * in one gap together in batch order: all but those it refused for another
 * of its operations. Each it applied applies alone, each it refused is
 * refused alone for the same reason.
 */
const checkCase = async ({ mode, prior, steps }: Case) => {
  const operations = steps.map(operationOf);
  const before = prior.map((step, index) => [
    operationOf(step, `prior-${index}`),
  ]);
  const {
    blocks: found,
    deletedMarks,
    insertedMarks,
  } = await run({ mode, batches: before });
  const blocks = found.map(({ id }) => id);
  // The gap a table lands in alone. The fixture's paragraphs all hold words:
  // an empty one is one a pending deletion takes whole, and its two sides are
  // one gap, which the batch's blocks share in batch order.
  const gaps = new Map<Step, number>();
  for (const [index, step] of steps.entries()) {
    if (step.type !== "table") continue;
    const alone = await run({
      mode,
      batches: [...before, [operationOf(step, index)]],
    });
    const landed = alone.blocks.findIndex(({ id }) => !blocks.includes(id));
    const gap =
      landed < 0
        ? blocks.length
        : alone.blocks.slice(0, landed).filter(({ id }) => blocks.includes(id))
            .length;
    gaps.set(step, gap);
  }
  const physicalGaps = new Map(gaps);
  // Accepting and rejecting reveal where a table remains after the pending
  // paragraph marks have resolved.
  const resolved = mode !== "direct" && gaps.size > 0;
  const batch = await run({
    mode,
    batches: [...before, operations],
    resolved,
  });
  // Once a pending whole-paragraph removal is accepted, a table after its
  // predecessor and one before its follower share one gap. Keep every other
  // table at the isolated physical gap measured above.
  const removedBlocks = prior
    .flatMap((step) => {
      if (step.type === "delete") return [step.block];
      if (step.type === "merge") return [step.block + 1];
      return [];
    })
    .filter((block) =>
      found.some(({ id, text }) => id === IDS[block] && text === ""),
    );
  // A new tracked deletion of the follower keeps that boundary distinct.
  // Otherwise the entire run disappears, even when no table names one of
  // its interior boundaries.
  const disappears = new Set(
    removedBlocks.filter(
      (removed) =>
        mode !== "tracked-changes" ||
        !steps.some(
          (step, index) =>
            step.type === "delete" &&
            step.block === removed + 1 &&
            batch.applied.includes(operations[index]?.id ?? ""),
        ),
    ),
  );
  const sharedGaps = [...disappears].flatMap((removed) => {
    if (disappears.has(removed - 1)) return [];
    let last = removed;
    while (disappears.has(last + 1)) last += 1;
    const start = blocks.indexOf(IDS[removed] ?? "");
    const end = blocks.indexOf(IDS[last] ?? "") + 1;
    const tables = steps.filter(
      (step): step is Extract<Step, { type: "table" }> => {
        if (step.type !== "table") return false;
        if (step.block >= removed - 1 && step.block <= last + 1) {
          const boundary = step.block + (step.side === "after" ? 1 : 0);
          return boundary >= removed && boundary <= last + 1;
        }
        const gap = physicalGaps.get(step) ?? panic("Expected a table gap");
        return gap >= start && gap <= end;
      },
    );
    // A pending join can redirect either insertion to the far end of
    // surviving text. Only empty paragraphs can disappear between them.
    return tables.flatMap((left, index) =>
      tables.slice(index + 1).flatMap((right) => {
        const a = physicalGaps.get(left) ?? panic("Expected a table gap");
        const b = physicalGaps.get(right) ?? panic("Expected a table gap");
        const between = found.slice(Math.min(a, b), Math.max(a, b));
        return between.every(({ text }) => text === "") ? [[left, right]] : [];
      }),
    );
  });
  // A table can border two removals. Propagate the minimum through every
  // linked boundary, regardless of the order in which removals were recorded.
  let changed: boolean;
  do {
    changed = false;
    for (const around of sharedGaps) {
      const resolvedGap = Math.min(
        ...around.map(
          (step) => gaps.get(step) ?? panic("Expected a table gap"),
        ),
      );
      for (const step of around) {
        if (gaps.get(step) === resolvedGap) continue;
        gaps.set(step, resolvedGap);
        changed = true;
      }
    }
  } while (changed);
  const batchOnly = new Set(
    batch.skipped.flatMap((skip) => {
      const [id, reason] = skip.split(": ");
      if (id === undefined) return [];
      if (
        BATCH_ONLY_REASONS.has(reason ?? "") ||
        isRetractedSplitWithBatchMergeRefusal({
          id,
          reason: reason ?? "",
          steps,
          operations,
          insertedMarks,
          applied: batch.applied,
        })
      )
        return [id];
      return [];
    }),
  );
  const ranks = {
    blocks,
    gaps,
  };
  // A table standing inside a pending join keeps its two paragraphs apart.
  const stopsJoinAfter = (position: number): boolean =>
    position >= 0 &&
    steps.some(
      (step, index) =>
        physicalGaps.get(step) === position + 1 &&
        batch.applied.includes(operations[index]?.id ?? ""),
    );
  // The paragraph a pending join from `block` runs into: the next one, or
  // past the ones whose marks go too, a paragraph already pending whole
  // removal among them; none past a table standing in the join.
  const joinSurvivor = (block: number): number | undefined => {
    if (stopsJoinAfter(blocks.indexOf(IDS[block] ?? ""))) return undefined;
    let at = block + 1;
    while (deletedMarks.has(IDS[at] ?? "")) {
      if (stopsJoinAfter(blocks.indexOf(IDS[at] ?? ""))) return undefined;
      at += 1;
    }
    return IDS[at] === undefined ? undefined : at;
  };
  // Tracked, deleting a paragraph moves where the words a pending join runs
  // into it join, so the batch edits the paragraph whose mark the earlier
  // merge or deletion took before that deletion.
  const joinedInto = (step: Step): number | undefined => {
    if (
      mode !== "tracked-changes" ||
      step.type === "table" ||
      !prior.some(
        (earlier) =>
          (earlier.type === "merge" || earlier.type === "delete") &&
          earlier.block === step.block,
      )
    )
      return undefined;
    const survivor = joinSurvivor(step.block);
    return survivor !== undefined &&
      steps.some((other) => other.type === "delete" && other.block === survivor)
      ? survivor
      : undefined;
  };
  // Tracked, a merge requested after the deletion of its target from a source
  // already pending whole removal runs after that deletion so its separator
  // stays on the surviving join.
  const deletionBeforeMerge = (
    step: Step,
    index: number,
  ): number | undefined => {
    if (
      mode !== "tracked-changes" ||
      step.type !== "merge" ||
      !removedBlocks.includes(step.block)
    )
      return undefined;
    const deletionIndex = steps.findIndex(
      (other, otherIndex) =>
        otherIndex < index &&
        other.type === "delete" &&
        other.block === step.block + 1,
    );
    return deletionIndex >= 0 ? deletionIndex : undefined;
  };
  const retainedSources = new Map<number, string>();
  for (const [index, step] of steps.entries()) {
    const deletion = deletionBeforeMerge(step, index);
    if (
      deletion !== undefined &&
      batch.applied.includes(operations[index]?.id ?? "")
    )
      retainedSources.set(
        deletion,
        IDS[step.block] ?? panic("Expected a merge source"),
      );
  }
  // The first paragraph of the pending join into `block`: tracked, deleting
  // `block` removes the join from there, so the tables in the gap before
  // that paragraph land ahead of the deletion, as they do beside the
  // paragraph alone.
  const joinOpening = (position: number, deletion: number): number => {
    if (mode !== "tracked-changes") return position;
    let opening = position;
    for (let previous = position - 1; previous >= 0; previous--) {
      const id = blocks.at(previous);
      if (id === undefined || !deletedMarks.has(id) || stopsJoinAfter(previous))
        break;
      // A later merge still owns its source and can put text there.
      if (id !== retainedSources.get(deletion)) opening = previous;
    }
    return opening;
  };
  const rankOfStep = (step: Step, index: number): number => {
    const deletionIndex = deletionBeforeMerge(step, index);
    if (deletionIndex !== undefined) {
      const deletion =
        steps[deletionIndex] ?? panic("Expected a deletion step");
      return rankOfStep(deletion, deletionIndex) - 0.0625;
    }
    // Right before that deletion, after the tables put after it.
    const survivor = joinedInto(step);
    if (survivor !== undefined)
      return rankOf({ ...step, block: survivor }, ranks) + 0.375;
    if (step.type !== "delete") return rankOf(step, ranks);
    const position = rankOf(step, ranks);
    const opening = joinOpening(position, index);
    // An explicitly deleted join source gives up its words before the
    // survivor is deleted. Otherwise the survivor's singleton takes both.
    let afterSources = position;
    for (const other of steps) {
      if (other.type !== "delete") continue;
      const sourceRank = rankOf(other, ranks);
      if (sourceRank >= opening && sourceRank < position)
        afterSources = Math.min(afterSources, sourceRank);
    }
    if (afterSources < position) return afterSources - 0.125;
    return opening === position ? position : opening + 0.125;
  };
  const ranked = steps
    .map((step, index) => ({
      operation: operations[index] ?? panic("Expected an operation"),
      table: step.type === "table",
      rank: rankOfStep(step, index),
    }))
    .filter(({ operation }) => !batchOnly.has(operation.id))
    .toSorted((left, right) => right.rank - left.rank);
  const order: FolioDocumentOperation[][] = [];
  let tableRank: number | undefined;
  for (const { operation, rank, table } of ranked) {
    const group = order.at(-1);
    if (table && rank === tableRank && group !== undefined)
      group.push(operation);
    else order.push([operation]);
    tableRank = table ? rank : undefined;
  }
  // Merging the halves of a pending split retires the first half's ID.
  // Tables that use that half as an anchor need it present on replay.
  const ordered = orderAddressingBeforeRemoval(order, (group) => ({
    addresses: group.flatMap((operation) =>
      operation.type === "insertTable" ? [operation.blockId] : [],
    ),
    removes: group.flatMap((operation) =>
      operation.type === "mergeBlockWithNext" &&
      insertedMarks.has(operation.blockId) &&
      batch.applied.includes(operation.id)
        ? [operation.blockId]
        : [],
    ),
  }));
  const oneAtATime = await run({
    mode,
    batches: [...before, ...ordered],
    resolved,
  });
  expect(oneAtATime.skipped.toSorted()).toEqual(
    batch.skipped
      .filter((skip) => !batchOnly.has(skip.split(": ")[0] ?? ""))
      .toSorted(),
  );
  expect(oneAtATime.body).toEqual(batch.body);
};

const merge = (block: number, properties?: Properties): Step => ({
  type: "merge",
  block,
  properties,
});

const LEVEL_ONLY = {
  styleId: null,
  numbering: { kind: "levelOnly", ilvl: 1 },
} as const satisfies Properties;

const table = (block: number, side: "before" | "after"): Step => ({
  type: "table",
  block,
  side,
});

/**
 * Tables beside a paragraph the batch deletes: after it and after the one
 * before it, which lands once the deletion has run; before and after it;
 * after it and the one before it once earlier calls split it and deleted
 * that one (#1356 flow 32ab93066d473a27). Beside a merge carrying properties
 * after earlier merges carrying them, the second refused (#1356 flow
 * 9d2ba4fb6c7a7388). Before the paragraph after the one a merge joins, which
 * the batch deletes: the merge then meets the table and is refused.
 */
const tableCases = (mode: FolioDocumentOperationMode): [Case][] => [
  [
    {
      mode,
      prior: [],
      steps: [merge(0), table(2, "before"), { type: "delete", block: 1 }],
    },
  ],
  [
    {
      mode,
      prior: [],
      steps: [
        table(1, "after"),
        table(2, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
  [
    {
      mode,
      prior: [],
      steps: [
        table(2, "before"),
        table(2, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
  [
    {
      mode,
      prior: [
        { type: "split", block: 3, first: undefined, second: undefined },
        { type: "delete", block: 2 },
      ],
      steps: [
        table(2, "after"),
        { type: "delete", block: 3 },
        table(3, "after"),
      ],
    },
  ],
  [
    {
      mode,
      prior: [
        merge(1, {
          numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
        }),
        merge(0, { alignment: "center" }),
      ],
      steps: [
        merge(1, { alignment: "center" }),
        table(0, "after"),
        { type: "delete", block: 2 },
      ],
    },
  ],
];

/**
 * Merges in a chain: each carrying the merged paragraph's properties; plain,
 * where the earlier join's change would go back to the paragraph's own
 * properties; and over a paragraph an earlier call deleted, carrying the
 * properties the later merge already set. Tables beside deletions
 * (`tableCases`).
 */
const MODES = ["direct", "tracked-changes"] as const;

const examples: [Case][] = MODES.flatMap(tableCases).concat(
  MODES.flatMap((mode): [Case][] => [
    [
      {
        mode,
        prior: [],
        steps: [
          merge(0, LEVEL_ONLY),
          merge(1, {
            numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
          }),
        ],
      },
    ],
    [{ mode, prior: [], steps: [merge(1), merge(2)] }],
    [
      {
        mode,
        prior: [{ type: "delete", block: 2 }],
        steps: [
          merge(1, LEVEL_ONLY),
          merge(3, LEVEL_ONLY),
          {
            type: "properties",
            block: 0,
            properties: {
              numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
            },
          },
        ],
      },
    ],
  ]),
);

/**
 * Not yet a case: a table beside a pending join whose paragraph the batch
 * splits. The batch places it by the join as it read it; one at a time, the
 * split moves the join's first paragraph first.
 */
const placeable = ({ mode, prior, steps }: Case): boolean =>
  mode === "direct" ||
  !steps.some(({ type }) => type === "table") ||
  !steps.some(
    (step) =>
      step.type === "split" &&
      prior.some(
        (earlier) =>
          (earlier.type === "merge" || earlier.type === "delete") &&
          earlier.block === step.block,
      ),
  );

describe("a batch of paragraph-structure operations", () => {
  test(
    "leaves what its applied operations leave one at a time",
    async () => {
      await assertProperty(
        fc.property(caseArbitrary.filter(placeable), checkCase),
        {
          id: "a batch of paragraph-structure operations equals its applied operations one at a time",
          numRuns: 60,
          examples,
        },
      );
    },
    propertyTestTimeout(60_000),
  );
});

describe("a merge whose merged paragraph a later merge of the batch joins on", () => {
  test("tracked: is refused, as it is after that merge alone", async () => {
    const operations = [
      merge(0, LEVEL_ONLY),
      merge(1, {
        numbering: paragraphNumberingReference({ numId: 7, ilvl: 0 }),
      }),
    ].map(operationOf);
    const batch = await run({
      mode: "tracked-changes",
      batches: [operations],
    });
    expect(batch.applied).toEqual(["op-1"]);
    expect(batch.skipped).toEqual(["op-0: pendingParagraphPropertyChange"]);
    const oneAtATime = await run({
      mode: "tracked-changes",
      batches: operations.toReversed().map((operation) => [operation]),
    });
    expect(oneAtATime.skipped).toEqual([
      "op-0: pendingParagraphPropertyChange",
    ]);
    expect(oneAtATime.body).toEqual(batch.body);
  });
});

describe("batch-only refusal of a retracted split holding a batch merge's property change", () => {
  test("accepts the refusal for seed -95143480 (split(3), then batch [merge(2), merge(3)])", async () => {
    await checkCase({
      mode: "tracked-changes",
      prior: [{ type: "split", block: 3, first: undefined, second: undefined }],
      steps: [merge(2), merge(3)],
    });
  });

  test("rejects another reason, another operation, non-inserted break, or no earlier merge in the batch", () => {
    const steps: readonly Step[] = [merge(2), merge(3)];
    const operations = steps.map(operationOf);
    const insertedMarks = new Set([IDS[3] ?? ""]);
    const applied = ["op-0"];

    // Positive control
    expect(
      isRetractedSplitWithBatchMergeRefusal({
        id: "op-1",
        reason: "pendingParagraphPropertyChange",
        steps,
        operations,
        insertedMarks,
        applied,
      }),
    ).toBe(true);

    // Negative 1: another reason
    expect(
      isRetractedSplitWithBatchMergeRefusal({
        id: "op-1",
        reason: "pendingParagraphMarkDeletion",
        steps,
        operations,
        insertedMarks,
        applied,
      }),
    ).toBe(false);

    // Negative 2: another operation refused (not a merge retracting an inserted break)
    expect(
      isRetractedSplitWithBatchMergeRefusal({
        id: "op-0",
        reason: "pendingParagraphPropertyChange",
        steps,
        operations,
        insertedMarks,
        applied: ["op-1"],
      }),
    ).toBe(false);
    const withDelete: readonly Step[] = [
      merge(2),
      { type: "delete", block: 3 },
    ];
    expect(
      isRetractedSplitWithBatchMergeRefusal({
        id: "op-1",
        reason: "pendingParagraphPropertyChange",
        steps: withDelete,
        operations: withDelete.map(operationOf),
        insertedMarks,
        applied,
      }),
    ).toBe(false);

    // Negative 3: no earlier merge in the batch
    const alone: readonly Step[] = [merge(3)];
    expect(
      isRetractedSplitWithBatchMergeRefusal({
        id: "op-0",
        reason: "pendingParagraphPropertyChange",
        steps: alone,
        operations: alone.map(operationOf),
        insertedMarks,
        applied: [],
      }),
    ).toBe(false);
  });
});
