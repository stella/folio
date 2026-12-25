/**
 * Blocks a reviewer puts beside one anchor land in the order they were
 * requested, applied directly, as tracked changes accepted, and as
 * suggestions accepted and then accepted as tracked changes, whatever else
 * the batch does there.
 *
 * The anchor may be the story's last paragraph, or have a paragraph after
 * it, with a table between the two that stays or that a first batch deletes
 * (as a tracked change still pending, unless applied directly); or the
 * paragraph after it ends the story and a first batch deletes it, so the
 * anchor's break is pending removal. Every batch puts one to five blocks of
 * mixed kinds (a paragraph, two paragraphs from one text, a paragraph
 * starting a new list, a table or a signature table, whichever the mode has;
 * no operation inserts a block content control) before or after the anchor,
 * after the table, or before the next paragraph. A paragraph asks for a
 * heading style, an alignment or nothing. The last batch may delete the
 * anchor too. Between batches the reviewer may save and reopen the package,
 * accept every change, or both.
 *
 * A block put after a block lands right after it, and after what the batch
 * already put right after it; one put before a block lands right before it,
 * past the blocks there that accepting removes whole (`requestedOrder`, the
 * rule "Gaps" of docs/document-operation-batches.md). Each keeps the
 * properties it asked for, over those of the block it is put beside: the
 * anchor, or the block of the batch it follows.
 *
 * A block's id is its paragraph's: accepting a join leaves the next
 * paragraph's id (the reference rule), so the blocks the sides name are read
 * again by their words after every resolution (`heldBlockIds`).
 *
 * A case saves and reopens a package a few times, about 50 ms; the budget is
 * 120 s for the stated runs, scaled by the nightly factor.
 */

import { expect, test } from "bun:test";
import fc from "fast-check";

import { checkCoverageSample } from "../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { expectBatchEqualsReplay } from "../__tests__/batchEqualsReplay";
import { type HeldBlockIds, heldBlockIds } from "../__tests__/heldBlockIds";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import type { HeadlessReviewerSession } from "../types/canonicalCapabilities";
import { toArrayBuffer } from "../utils/docxInput";
import { FolioDocxReviewer } from "./headless";

type Mode = "direct" | "tracked-changes" | "suggested";
type Kind = "paragraph" | "paragraphs" | "newList" | "table" | "signature";
type Side = "beforeAnchor" | "afterAnchor" | "afterTable" | "beforeNext";
type Between = "nothing" | "reopen" | "accept" | "reopenAndAccept";
/** What a paragraph asks for: a heading style, an alignment, or nothing. */
type Look = "plain" | "heading" | "centered";
type Insertion = { kind: Kind; side: Side; look: Look };
type Batch = { insertions: Insertion[]; deletesAnchor: boolean };
type Case = {
  anchorIsLast: boolean;
  /** A table between the anchor and the next paragraph, and what happens to it. */
  table: "none" | "kept" | "removed";
  /** The next paragraph ends the story, and a first batch deletes it. */
  nextRemoved: boolean;
  mode: Exclude<Mode, "direct">;
  batches: Batch[];
  between: Between[];
};

/** A block once accepted: its words, whether a table holds it, and how it looks. */
type Block = {
  text: string;
  inTable: boolean;
  styleId: string | undefined;
  alignment: string | undefined;
};
/** What the requested order names: an insertion, or a block that was there. */
type Placed = { label: string; table: boolean };

const OPENING = "Opening clause.";
/** The style the opening heading defines, which a paragraph may ask for. */
const HEADING = "Heading2";
const ANCHOR = "Anchor clause.";
const NEXT = "Next clause.";
const TABLE = "TBL";
const LABEL = /\b(?:B\dI\d|TBL)\b/u;

/**
 * Who put `block` there: the insertion its words name, or the paragraph it
 * is. A signature table's other cells (rules, captions) belong to the party
 * named before them.
 */
const labelsOf = (blocks: readonly Block[]): string[] => {
  const labels: string[] = [];
  for (const block of blocks) {
    const label =
      LABEL.exec(block.text)?.[0] ??
      (block.inTable ? labels.at(-1) : block.text);
    if (label !== undefined && label !== labels.at(-1)) labels.push(label);
  }
  return labels;
};

const looking = (look: Look) => {
  switch (look) {
    case "plain":
      return {};
    case "heading":
      return { styleId: HEADING };
    case "centered":
      return { alignment: "center" } as const;
  }
};

const insertionOf = (
  { kind, look }: Insertion,
  label: string,
  anchor: { blockId: string; after: boolean; besideTable?: boolean },
): FolioDocumentOperation => {
  const id = `insert-${label}`;
  const position = anchor.after ? "after" : "before";
  const beside = {
    type: anchor.after ? "insertAfterBlock" : "insertBeforeBlock",
    blockId: anchor.blockId,
    ...(anchor.besideTable === true && {
      tablePlacement: "besideTable" as const,
    }),
  } as const;
  switch (kind) {
    case "paragraph":
      return { id, ...beside, text: `${label} alone.`, ...looking(look) };
    case "paragraphs":
      return {
        id,
        ...beside,
        text: `${label} first.\n${label} second.`,
        ...looking(look),
        // Both paragraphs ask for the look, so both are checked for it.
        formattingScope: "allParagraphs",
      };
    case "newList":
      return {
        id,
        ...beside,
        text: `${label} listed.`,
        numbering: { kind: "newList", format: "numbered" },
      };
    case "table":
      return {
        id,
        type: "insertTable",
        blockId: anchor.blockId,
        position,
        rows: [[`${label} term`, `${label} value`]],
      };
    case "signature":
      return {
        id,
        type: "insertSignatureTable",
        blockId: anchor.blockId,
        position,
        parties: [{ name: `${label} signer`, signatories: [] }],
      };
  }
};

/** What stands between the anchor and the next paragraph, in order. */
type Stretch = (Placed & { isTable?: true })[];

type ReadLook = { heading: boolean; centered: boolean };

/** How each inserted paragraph reads, beside what it asked for and what it is to read as. */
const looksOf = (
  blocks: readonly Block[],
  looks: ReadonlyMap<string, { asked: Look; reads: ReadLook | undefined }>,
) =>
  blocks.flatMap((block) => {
    const named = LABEL.exec(block.text)?.[0];
    const look = named === undefined ? undefined : looks.get(named);
    if (look === undefined || block.inTable) return [];
    return [
      {
        label: named,
        asked: look.asked,
        expected: look.reads,
        reads: {
          heading: block.styleId === HEADING,
          centered: block.alignment === "center",
        },
      },
    ];
  });

/**
 * `stretch` once a batch put `insertions` there, each at its turn. After the
 * anchor or the table is right after it and what the batch already put there;
 * before the next paragraph is right before it, or before the table there
 * when accepting removes it.
 */
const requestedOrder = (
  stretch: Stretch,
  insertions: readonly (Placed & { side: Side })[],
  tableGoes: boolean,
): Stretch => {
  const result = [...stretch];
  const lastAfter = new Map<Side, Stretch[number]>();
  for (const { side, ...placed } of insertions) {
    if (side === "beforeNext") {
      const beforeTable = tableGoes && result.at(-1)?.isTable === true;
      result.splice(beforeTable ? -1 : result.length, 0, placed);
      continue;
    }
    const last =
      lastAfter.get(side) ??
      (side === "afterTable"
        ? result.find((entry) => entry.isTable === true)
        : undefined);
    result.splice(last === undefined ? 0 : result.indexOf(last) + 1, 0, placed);
    lastAfter.set(side, placed);
  }
  return result;
};

/**
 * The look an inserted paragraph ends with: what it asked for, over the look
 * of the block of its batch it follows. Undefined where that is no paragraph
 * that states one.
 */
const looksAsked = (
  insertions: readonly (Insertion & { label: string })[],
): { label: string; asked: Look; reads: ReadLook | undefined }[] => {
  const followed = new Map<Side, ReadLook | undefined>();
  return insertions.flatMap(({ kind, side, look, label: name }) => {
    const states = kind === "paragraph" || kind === "paragraphs";
    const beside =
      (side === "afterAnchor" || side === "afterTable") && followed.has(side)
        ? followed.get(side)
        : { heading: false, centered: false };
    const reads =
      !states || beside === undefined
        ? undefined
        : {
            heading: look === "heading" || beside.heading,
            centered: look === "centered" || beside.centered,
          };
    followed.set(side, reads);
    return states ? [{ label: name, asked: look, reads }] : [];
  });
};

/** The block `side` puts blocks beside, as `held` reads it, and on which side. */
const anchorOf = (held: HeldBlockIds<Side>, side: Side) => {
  const blockId = held(side);
  if (blockId === undefined) throw new Error(`No block for ${side}`);
  return {
    blockId,
    after: side !== "beforeNext" && side !== "beforeAnchor",
    // The table's cell names the table.
    besideTable: side === "afterTable",
  };
};

const open = async (
  setup: Case,
  session?: HeadlessReviewerSession,
): Promise<FolioDocxReviewer> => {
  const texts = [
    `## ${OPENING}`,
    ANCHOR,
    ...(setup.table === "none"
      ? []
      : [
          `| ${TABLE} one | ${TABLE} two |\n| --- | --- |\n| ${TABLE} three | ${TABLE} four |`,
        ]),
    ...(setup.anchorIsLast ? [] : [NEXT]),
  ];
  const bytes = (
    await ensureParaIds(await createDocx(fromMarkdown(texts.join("\n\n"))))
  ).docx;
  return FolioDocxReviewer.fromBuffer(bytes, {
    author: "Reviewer",
    ...(session === undefined ? {} : { session }),
  });
};

const reopen = async (
  reviewer: FolioDocxReviewer,
  session?: HeadlessReviewerSession,
): Promise<FolioDocxReviewer> =>
  FolioDocxReviewer.fromBuffer(await reviewer.toBuffer(), {
    author: "Reviewer",
    ...(session === undefined ? {} : { session }),
  });

/** The blocks a reader lists once every change is accepted and saved. */
const acceptedBlocks = async (
  reviewer: FolioDocxReviewer,
  session?: HeadlessReviewerSession,
): Promise<Block[]> => {
  reviewer.acceptAll();
  return (await reopen(reviewer, session))
    .snapshot()
    .blocks.filter((block) => block.text.length > 0)
    .map((block) => ({
      text: block.text,
      inTable: block.table !== undefined,
      styleId: block.styleId ?? undefined,
      alignment: block.directAlignment ?? undefined,
    }));
};

/** Apply `operations` in `mode`, accepting what it suggests as tracked changes. */
const applyBatch = (
  reviewer: FolioDocxReviewer,
  mode: Mode,
  operations: FolioDocumentOperation[],
  allowSkips = false,
) => {
  const result = reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      atomic: false,
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  if (!allowSkips) expect(result.skipped).toEqual([]);
  // A suggestion stays out of the package until accepted, which turns it
  // into an ordinary tracked change.
  const suggestionIds = new Set(
    result.applied.flatMap(({ suggestionId }) => suggestionId ?? []),
  );
  for (const suggestionId of suggestionIds) {
    expect(reviewer.acceptSuggestion(suggestionId)).toBe(true);
  }
  return result;
};

/**
 * Replay `setup` in `mode`: the blocks accepting leaves, and the blocks the
 * requested order says.
 */
const replay = async (
  setup: Case,
  mode: Mode,
  session?: HeadlessReviewerSession,
  verifyReplay = false,
) => {
  let reviewer = await open(setup, session);
  // What each side puts blocks beside, by its words: accepting can join the
  // anchor into the paragraph after it, which keeps that one's id, so the ids
  // are read again after every resolution (a block pending deletion reads no
  // words, and keeps the id it had while it is listed).
  const words: Record<Side, string | undefined> = {
    beforeAnchor: ANCHOR,
    afterAnchor: ANCHOR,
    afterTable: setup.table === "none" ? undefined : `${TABLE} one`,
    beforeNext: setup.anchorIsLast ? undefined : NEXT,
  };
  let held = heldBlockIds(reviewer, words);
  let stretch: Stretch =
    setup.table === "none"
      ? []
      : [{ label: TABLE, table: true, isTable: true }];
  if (setup.nextRemoved) {
    // The story's last paragraph, deleted: the anchor's break goes instead.
    applyBatch(reviewer, mode === "direct" ? "direct" : "tracked-changes", [
      {
        id: "delete-next",
        type: "deleteBlock",
        blockId: anchorOf(held, "beforeNext").blockId,
      },
    ]);
    held = heldBlockIds(reviewer, words, held);
  }
  if (setup.table === "removed") {
    // Another reviewer's pending deletion, unless applied directly.
    applyBatch(reviewer, mode === "direct" ? "direct" : "tracked-changes", [
      {
        id: "delete-table",
        type: "deleteTable",
        blockId: anchorOf(held, "afterTable").blockId,
      },
    ]);
    held = heldBlockIds(reviewer, words, held);
  }
  /** What stands right before the anchor, after the opening, in order. */
  const ahead: Placed[] = [];
  const looks = new Map<string, { asked: Look; reads: ReadLook | undefined }>();
  let refused = 0;
  for (const [index, batch] of setup.batches.entries()) {
    const operations: FolioDocumentOperation[] = [];
    for (const [at, insertion] of batch.insertions.entries()) {
      operations.push(
        insertionOf(
          insertion,
          `B${index}I${at}`,
          anchorOf(held, insertion.side),
        ),
      );
    }
    if (batch.deletesAnchor) {
      operations.push({
        id: "delete",
        type: "deleteBlock",
        blockId: anchorOf(held, "beforeAnchor").blockId,
      });
    }
    if (verifyReplay) {
      await expectBatchEqualsReplay({
        bytes: await reviewer.toBuffer(),
        mode,
        operations,
        author: "Reviewer",
        atomic: false,
      });
    }
    const { skipped } = applyBatch(reviewer, mode, operations, verifyReplay);
    refused += skipped.length;
    // What a separate call refuses at its turn is put nowhere.
    const refusedIds = new Set(skipped.map(({ id }) => id));
    const landed = batch.insertions.flatMap((insertion, at) => {
      const name = `B${index}I${at}`;
      return refusedIds.has(`insert-${name}`)
        ? []
        : [{ ...insertion, label: name }];
    });
    const placed = landed.map(({ kind, side, label: name }) => ({
      label: name,
      table: kind === "table" || kind === "signature",
      side,
    }));
    for (const { label: name, ...look } of looksAsked(landed))
      looks.set(name, look);
    // Before the anchor is one gap, after what earlier batches put there.
    for (const { side, label: name, table } of placed) {
      if (side === "beforeAnchor") ahead.push({ label: name, table });
    }
    stretch = requestedOrder(
      stretch,
      placed.filter(({ side }) => side !== "beforeAnchor"),
      setup.table === "removed",
    );
    const step = setup.between[index] ?? "nothing";
    if (step === "reopen" || step === "reopenAndAccept") {
      reviewer = await reopen(reviewer, session);
    }
    if (step === "accept" || step === "reopenAndAccept") {
      reviewer.acceptAll();
    }
    held = heldBlockIds(reviewer, words, held);
  }
  const deleted = setup.batches.some((batch) => batch.deletesAnchor);
  const accepted = await acceptedBlocks(reviewer, session);
  return {
    accepted,
    looks: looksOf(accepted, looks),
    /** How many operations were refused, as separate calls are. */
    refused,
    /** What stands between the anchor and the next paragraph while pending. */
    pending: stretch.map(({ label, table }) => ({ label, table })),
    /** What stands before the anchor, after the opening. */
    ahead,
    requested: [
      { label: OPENING, table: false },
      ...ahead,
      ...(deleted ? [] : [{ label: ANCHOR, table: false }]),
      ...stretch
        .filter((entry) => !(entry.isTable && setup.table === "removed"))
        .map(({ label, table }) => ({ label, table })),
      ...(setup.anchorIsLast || setup.nextRemoved
        ? []
        : [{ label: NEXT, table: false }]),
    ],
  };
};

const kindsIn = (mode: Case["mode"]) =>
  fc.constantFrom<Kind[]>(
    "paragraph",
    "paragraphs",
    "newList",
    // A table has a tracked form and a signature table a suggested one.
    mode === "suggested" ? "signature" : "table",
  );

const caseArbitrary: fc.Arbitrary<Case> = fc
  .constantFrom<Case["mode"][]>("tracked-changes", "suggested")
  .chain((mode) =>
    // A suggestion beside the story's last paragraph fails to accept, or goes
    // with a suggested deletion of that paragraph, which is not about order:
    // suggestions keep a paragraph after the anchor. A table stands before
    // a paragraph.
    (mode === "suggested" ? fc.constant(false) : fc.boolean()).chain(
      (anchorIsLast) =>
        fc
          .record({
            anchorIsLast: fc.constant(anchorIsLast),
            table: anchorIsLast
              ? fc.constant<Case["table"]>("none")
              : fc.constantFrom<Case["table"][]>("none", "kept", "removed"),
            mode: fc.constant(mode),
          })
          .chain((setup) =>
            fc.record({
              anchorIsLast: fc.constant(setup.anchorIsLast),
              table: fc.constant(setup.table),
              mode: fc.constant(setup.mode),
              // Tracked only: a suggestion beside what then ends the story
              // fails to accept, as above.
              nextRemoved:
                setup.anchorIsLast ||
                setup.table !== "none" ||
                setup.mode === "suggested"
                  ? fc.constant(false)
                  : fc.boolean(),
            }),
          ),
    ),
  )
  .chain(({ anchorIsLast, table, mode, nextRemoved }) => {
    // A suggestion is refused beside a block pending deletion.
    const besideTable =
      table === "kept" || (table === "removed" && mode !== "suggested");
    const sides: Side[] = [
      "beforeAnchor",
      "afterAnchor",
      ...(besideTable ? (["afterTable"] as const) : []),
      ...(anchorIsLast || nextRemoved ? [] : (["beforeNext"] as const)),
    ];
    const insertionArbitrary = fc.record({
      kind: kindsIn(mode),
      side: fc.constantFrom(...sides),
      look: fc.constantFrom<Look[]>("plain", "heading", "centered"),
    });
    return fc
      .array(fc.array(insertionArbitrary, { minLength: 1, maxLength: 5 }), {
        minLength: 1,
        maxLength: 3,
      })
      .chain((batches) =>
        fc.record({
          anchorIsLast: fc.constant(anchorIsLast),
          table: fc.constant(table),
          mode: fc.constant(mode),
          nextRemoved: fc.constant(nextRemoved),
          // The anchor's own break pending removal is not deleted again.
          batches: (nextRemoved ? fc.constant(false) : fc.boolean()).map(
            (deletes) =>
              batches.map((insertions, index) => {
                const deletesAnchor = deletes && index === batches.length - 1;
                return {
                  // A suggestion is refused beside a block pending deletion.
                  insertions:
                    deletesAnchor && mode === "suggested"
                      ? insertions.map((insertion) =>
                          insertion.side === "beforeAnchor"
                            ? { ...insertion, side: "afterAnchor" as const }
                            : insertion,
                        )
                      : insertions,
                  deletesAnchor,
                };
              }),
          ),
          // Accepting the table's deletion takes away the table blocks are
          // put after.
          between: fc.array(
            table === "removed"
              ? fc.constantFrom<Between[]>("nothing", "reopen")
              : fc.constantFrom<Between[]>(
                  "nothing",
                  "reopen",
                  "accept",
                  "reopenAndAccept",
                ),
            { minLength: batches.length, maxLength: batches.length },
          ),
        }),
      );
  })
  .filter(({ nextRemoved, between, batches }) => {
    if (!nextRemoved) return true;
    // Sample a whole sequence before excluding a placement before its
    // admission: an intervening Accept can clear the pending break.
    const acceptedAt = between.findIndex(
      (step) => step === "accept" || step === "reopenAndAccept",
    );
    return batches.every(
      ({ insertions }, index) =>
        (acceptedAt >= 0 && index > acceptedAt) ||
        insertions.every(
          ({ kind, side }) => kind !== "table" || side !== "afterAnchor",
        ),
    );
  });

/**
 * Two tables with nothing between them read as one table once saved, and a
 * story ends with a paragraph: neither is about order.
 */
const readsApart = (placed: readonly Placed[]): boolean =>
  placed.at(-1)?.table !== true &&
  placed.every((entry, index) => !entry.table || !placed[index + 1]?.table);

const label = (placed: readonly Placed[]): string[] =>
  placed.map((entry) => entry.label);

for (const session of ["canonical"] as const) {
  test(`tracked insertion of a table after a paragraph whose break is pending deletion (${session})`, async () => {
    const reviewer = await open(
      {
        anchorIsLast: false,
        table: "none",
        nextRemoved: true,
        mode: "tracked-changes",
        batches: [],
        between: [],
      },
      session,
    );
    const next = reviewer.snapshot().blocks.find(({ text }) => text === NEXT);
    if (next === undefined) throw new Error("Missing final paragraph.");
    applyBatch(reviewer, "tracked-changes", [
      { id: "delete-next", type: "deleteBlock", blockId: next.id },
    ]);

    const beforeTable = reviewer.snapshot();
    const anchor = beforeTable.blocks.find(({ text }) => text === ANCHOR);
    if (anchor === undefined) throw new Error("Missing table anchor.");
    const pending = reviewer.getChanges();
    const tableId = "insert-B0I0";
    const result = reviewer.applyOperations(
      [
        {
          id: tableId,
          type: "insertTable",
          blockId: anchor.id,
          rows: [["Cell"]],
        },
      ],
      { undefinedReferences: "refuse", mode: "tracked-changes" },
    );

    if (session === "canonical") {
      expect(result.applied).toEqual([]);
      expect(result.skipped).toEqual([
        {
          id: tableId,
          reason: "pendingParagraphMarkDeletion",
          message:
            "Accepting the pending deletion of this paragraph's break would run its words into the inserted table. Resolve that change first, or insert the table elsewhere.",
        },
      ]);
      expect(reviewer.snapshot()).toEqual(beforeTable);
      expect(reviewer.getChanges()).toEqual(pending);
      expect(reviewer.acceptAll().resolved).toBeGreaterThan(0);
      const accepted = reviewer
        .snapshot()
        .blocks.find(({ text }) => text === ANCHOR);
      if (accepted === undefined)
        throw new Error("Missing accepted table anchor");
      applyBatch(reviewer, "tracked-changes", [
        {
          id: tableId,
          type: "insertTable",
          blockId: accepted.id,
          rows: [["Cell"]],
        },
      ]);
    } else {
      expect(result.skipped).toEqual([]);
      expect(result.applied.map(({ id }) => id)).toEqual([tableId]);
    }
  });
}

test.each(["canonical"] as const)(
  "inserts before the next paragraph ahead of a removed table (%s)",
  async (session) => {
    const reviewed = await replay(
      {
        anchorIsLast: false,
        table: "removed",
        nextRemoved: false,
        mode: "tracked-changes",
        batches: [
          {
            insertions: [{ kind: "table", side: "beforeNext", look: "plain" }],
            deletesAnchor: false,
          },
          {
            insertions: [
              { kind: "paragraph", side: "beforeNext", look: "plain" },
            ],
            deletesAnchor: false,
          },
          {
            insertions: [
              { kind: "paragraph", side: "afterTable", look: "plain" },
            ],
            deletesAnchor: false,
          },
        ],
        between: ["nothing", "nothing", "nothing"],
      },
      "tracked-changes",
      session,
    );
    expect(labelsOf(reviewed.accepted)).toEqual([
      OPENING,
      ANCHOR,
      "B0I0",
      "B1I0",
      "B2I0",
      NEXT,
    ]);
  },
);

test.each(
  (["canonical"] as const).flatMap((session) =>
    (
      [
        ["heading", "plain"],
        ["plain", "heading", "plain"],
        ["centered", "heading", "plain"],
      ] satisfies Look[][]
    ).map((looks) => ({ session, looks, name: looks.join(", ") })),
  ),
)(
  "separate suggestions ahead of a removed table keep their own properties ($session: $name)",
  async ({ session, looks }) => {
    const setup: Case = {
      anchorIsLast: false,
      table: "removed",
      nextRemoved: false,
      mode: "suggested",
      batches: looks.map((look) => ({
        insertions: [{ kind: "paragraph", side: "beforeNext", look }],
        deletesAnchor: false,
      })),
      between: looks.map(() => "nothing"),
    };
    const reviewed = await replay(setup, "suggested", session);
    expect(labelsOf(reviewed.accepted)).toEqual(label(reviewed.requested));
    expect(reviewed.looks.map(({ reads }) => reads)).toEqual(
      looks.map((look) => ({
        heading: look === "heading",
        centered: look === "centered",
      })),
    );
    const direct = await replay(setup, "direct", session);
    expect(direct.accepted).toEqual(reviewed.accepted);
  },
);

test.each(["delete", "insert"] as const)(
  "replaces a table pending deletion in one direct batch (%s first)",
  async (first) => {
    const sample = await open(
      {
        anchorIsLast: false,
        table: "removed",
        nextRemoved: false,
        mode: "tracked-changes",
        batches: [],
        between: [],
      },
      "canonical",
    );
    const document = sample.toDocument();
    const table = document.package.document.content.at(2);
    const next = document.package.document.content.at(3);
    const cell =
      table?.type === "table"
        ? table.rows.at(0)?.cells.at(1)?.content.at(0)
        : undefined;
    if (cell?.type !== "paragraph" || next?.type !== "paragraph")
      throw new Error("Missing table replacement fixture");
    const cellId = "12345678";
    const nextId = "23456789";
    cell.paraId = cellId;
    next.paraId = nextId;
    const pending = await FolioDocxReviewer.fromBuffer(
      await createDocx(document),
      {
        session: "canonical",
      },
    );
    applyBatch(pending, "tracked-changes", [
      {
        id: "pending-table",
        type: "deleteTable",
        blockId: cellId,
      },
    ]);
    const editingReviewer = await reopen(pending, "canonical");
    const operations: FolioDocumentOperation[] = [
      {
        id: "remove-table",
        type: "deleteTable",
        blockId: cellId,
      },
      {
        id: "new-table",
        type: "insertTable",
        blockId: nextId,
        position: "before",
        rows: [["B0I0 term"]],
      },
    ];
    applyBatch(
      editingReviewer,
      "direct",
      first === "delete" ? operations : operations.toReversed(),
    );
    expect(
      labelsOf(await acceptedBlocks(editingReviewer, "canonical")),
    ).toEqual([OPENING, ANCHOR, "B0I0", NEXT]);
  },
);

// Two tables with nothing between them read as one table once saved, so the
// property leaves this order out: the deleted paragraph stays, emptied,
// between the table put before it and the one after it.
test.each(["paragraph, table", "table, paragraph, table"] as const)(
  "a deleted paragraph keeps a table put before it apart from the table after it in every mode (%s)",
  async (kinds) => {
    const blocks = async (mode: "direct" | "tracked-changes") => {
      const reviewer = await open(
        {
          anchorIsLast: false,
          table: "kept",
          nextRemoved: false,
          mode: "tracked-changes",
          batches: [],
          between: [],
        },
        "canonical",
      );
      const anchor = reviewer
        .snapshot()
        .blocks.find(({ text }) => text === ANCHOR);
      if (anchor === undefined) throw new Error("Missing anchor");
      const before = { blockId: anchor.id, after: false };
      const insertions = kinds.split(", ").map((kind): Insertion => ({
        kind: kind === "table" ? "table" : "paragraph",
        side: "beforeAnchor",
        look: "plain",
      }));
      applyBatch(reviewer, mode, [
        ...insertions.map((insertion, at) =>
          insertionOf(insertion, `B0I${at}`, before),
        ),
        { id: "delete", type: "deleteBlock", blockId: anchor.id },
      ]);
      reviewer.acceptAll();
      return (await reopen(reviewer, "canonical"))
        .snapshot()
        .blocks.map((block) => ({
          text: block.text,
          inTable: block.table !== undefined,
        }));
    };
    const direct = await blocks("direct");
    expect(direct).toEqual(await blocks("tracked-changes"));
    const gap = direct.findIndex(({ text }) => text === "");
    expect(gap).toBeGreaterThan(0);
    expect(direct.at(gap - 1)?.inTable).toBe(true);
    expect(direct.at(gap + 1)).toEqual({ text: `${TABLE} one`, inTable: true });
  },
);

test("insertion ahead of a removed table checks the break at its actual placement", async () => {
  const reviewer = await open(
    {
      anchorIsLast: false,
      table: "removed",
      nextRemoved: false,
      mode: "tracked-changes",
      batches: [],
      between: [],
    },
    "canonical",
  );
  const table = reviewer
    .snapshot()
    .blocks.find(({ text }) => text === `${TABLE} one`);
  if (table === undefined) throw new Error("Missing table cell");
  applyBatch(reviewer, "tracked-changes", [
    {
      id: "delete-table",
      type: "deleteTable",
      blockId: table.id,
    },
  ]);
  const document = reviewer.toDocument();
  const paragraph = document.package.document.content.at(1);
  if (paragraph?.type !== "paragraph")
    throw new Error("Missing paragraph before table");
  paragraph.pPrMark = {
    kind: "del",
    info: { id: 200, author: "Earlier", date: "2026-01-01T00:00:00Z" },
  };
  const pending = await FolioDocxReviewer.fromBuffer(
    await createDocx(document),
    {
      session: "canonical",
      author: "Reviewer",
    },
  );
  const next = pending.snapshot().blocks.find(({ text }) => text === NEXT);
  if (next === undefined) throw new Error("Missing paragraph after table");
  const before = pending.toDocument();
  const result = pending.applyOperations(
    [
      {
        id: "insert-table",
        type: "insertTable",
        blockId: next.id,
        position: "before",
        rows: [["Replacement cell"]],
      },
    ],
    { undefinedReferences: "refuse", mode: "tracked-changes" },
  );
  expect(result.applied).toEqual([]);
  expect(result.skipped.map(({ reason }) => reason)).toEqual([
    "pendingParagraphMarkDeletion",
  ]);
  expect(pending.toDocument()).toEqual(before);
});

const examples: [Case][] = [
  // A paragraph after the story's last paragraph, pending; then a paragraph
  // and a table after it in a batch that deletes it.
  [
    {
      anchorIsLast: true,
      table: "none",
      nextRemoved: false,
      mode: "tracked-changes",
      batches: [
        {
          insertions: [
            { kind: "paragraph", side: "afterAnchor", look: "centered" },
          ],
          deletesAnchor: false,
        },
        {
          insertions: [
            { kind: "paragraph", side: "afterAnchor", look: "centered" },
            { kind: "table", side: "afterAnchor", look: "plain" },
          ],
          deletesAnchor: true,
        },
      ],
      between: ["nothing", "nothing"],
    },
  ],
  // A paragraph after a table pending deletion, and a table after the
  // paragraph before it, in one batch.
  [
    {
      anchorIsLast: false,
      table: "removed",
      nextRemoved: false,
      mode: "tracked-changes",
      batches: [
        {
          insertions: [
            { kind: "paragraph", side: "afterTable", look: "centered" },
            { kind: "table", side: "afterAnchor", look: "plain" },
          ],
          deletesAnchor: false,
        },
      ],
      between: ["nothing"],
    },
  ],
  // The story's last paragraph deleted, so the anchor's break goes; then a
  // heading after the anchor and a plain paragraph before it in one batch.
  // The plain one reads as the anchor, not as the heading.
  [
    {
      anchorIsLast: false,
      table: "none",
      nextRemoved: true,
      mode: "tracked-changes",
      batches: [
        {
          insertions: [
            { kind: "paragraph", side: "afterAnchor", look: "heading" },
            { kind: "paragraph", side: "beforeAnchor", look: "plain" },
          ],
          deletesAnchor: false,
        },
      ],
      between: ["nothing"],
    },
  ],
];

/** Cases read, those with nothing refused, and those compared with direct. */
type Tally = { checked: number; whole: number; direct: number };

const createOrderProperty = (tally: Tally) =>
  fc.asyncProperty(caseArbitrary, async (setup) => {
    // Every generated batch sequence is checked against the contract
    // replay oracle in `setup.mode` (and in `direct` when the table is
    // still present to anchor `afterTable`).
    const reviewed = await replay(setup, setup.mode, undefined, true);
    const afterRemovedTable =
      setup.table === "removed" &&
      setup.batches.some((batch) =>
        batch.insertions.some(({ side }) => side === "afterTable"),
      );
    const direct = afterRemovedTable
      ? undefined
      : await replay(setup, "direct", undefined, true);

    // `replay` holds each refusal to what a call of its own answers; what
    // was refused is put nowhere, and the rest still stands in order.
    if (
      !readsApart(reviewed.requested) ||
      !readsApart([...reviewed.pending, { label: NEXT, table: false }])
    )
      return;
    expect(labelsOf(reviewed.accepted)).toEqual(label(reviewed.requested));
    const read = reviewed.looks.filter(
      ({ expected }) => expected !== undefined,
    );
    expect<{ name: string | undefined; reads: ReadLook | undefined }[]>(
      read.map(({ label: name, reads }) => ({ name, reads })),
    ).toEqual(
      read.map(({ label: name, expected }) => ({ name, reads: expected })),
    );
    tally.checked += 1;
    if (reviewed.refused > 0) return;
    tally.whole += 1;
    if (direct === undefined) return;
    expect(direct.accepted).toEqual(reviewed.accepted);
    tally.direct += 1;
  });

test(
  "blocks put beside one anchor match single-call replay in every mode",
  async () => {
    await assertProperty(
      createOrderProperty({ checked: 0, whole: 0, direct: 0 }),
      {
        id: "blocks put beside one anchor land in requested order in every mode",
        numRuns: 80,
        examples,
      },
    );
  },
  propertyTestTimeout(120_000),
);

test(
  "the cases beside one anchor reach order, looks and the direct comparison",
  async () => {
    const tally = { checked: 0, whole: 0, direct: 0 };
    await checkCoverageSample(createOrderProperty(tally), 60);
    expect(tally.checked).toBeGreaterThan(20);
    expect(tally.whole).toBeGreaterThan(15);
    expect(tally.direct).toBeGreaterThan(10);
  },
  propertyTestTimeout(120_000),
);

test(
  "an insertion at a pending-join destination follows every earlier split of its source",
  async () => {
    const source = await ensureParaIds(
      await createDocx(
        fromMarkdown(
          "1. Numbered clause one\n\nUnnumbered body text.\n\nClosing words.",
        ),
      ),
    );
    const original = await FolioDocxReviewer.fromBuffer(
      await toArrayBuffer(source.docx),
      { author: "First", session: "canonical" },
    );
    const numbered = original
      .snapshot()
      .blocks.find(({ text }) => text === "Numbered clause one");
    const body = original
      .snapshot()
      .blocks.find(({ text }) => text === "Unnumbered body text.");
    if (numbered === undefined || body === undefined)
      throw new Error("Missing split insertion property blocks");
    const setup = original.applyOperations(
      [
        {
          id: "merge",
          type: "mergeBlockWithNext",
          blockId: numbered.id,
          separator: " ",
          mergedParagraphProperties: { numbering: { kind: "none" } },
        },
      ],
      {
        snapshot: original.snapshot(),
        mode: "tracked-changes",
        undefinedReferences: "refuse",
      },
    );
    expect(setup.skipped).toEqual([]);
    const setupBytes = await original.toBuffer();
    const openSetup = () =>
      FolioDocxReviewer.fromBuffer(setupBytes, {
        author: "Second",
        session: "canonical",
      });
    const read = (reviewer: FolioDocxReviewer) =>
      reviewer.snapshot().blocks.map(({ text }) => text);

    await assertProperty(
      fc.asyncProperty(
        fc.integer({ min: 1, max: "Numbered clause one".length }),
        fc.constantFrom("Inserted.", "Élément.", "合同条項。", "😀 clause."),
        async (offset, text) => {
          const batch = await openSetup();
          const sequential = await openSetup();
          const operations = [
            {
              id: "split",
              type: "splitBlock",
              blockId: numbered.id,
              offset,
            },
            {
              id: "insert",
              type: "insertBeforeBlock",
              blockId: body.id,
              text,
            },
          ] satisfies FolioDocumentOperation[];
          const applied = batch.applyOperations(operations, {
            mode: "tracked-changes",
            undefinedReferences: "refuse",
          });
          expect(applied.skipped).toEqual([]);
          for (const operation of operations) {
            const result = sequential.applyOperations([operation], {
              mode: "tracked-changes",
              undefinedReferences: "refuse",
            });
            expect(result.skipped).toEqual([]);
          }
          batch.acceptAll();
          sequential.acceptAll();
          expect(read(batch)).toEqual(read(sequential));
        },
      ),
      {
        id: "pending-join-destination-insertion-follows-source-split",
        numRuns: 24,
      },
    );
  },
  propertyTestTimeout(120_000),
);
