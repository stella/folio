import { expect, test } from "bun:test";
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../document-operations";
import { parseDocx } from "../docx/parser";
import { createDocx } from "../docx/rezip";
import { paragraph } from "../docx/server/build";
import {
  JOINED_PARAGRAPH_ATTR_NAMES,
  joinedParagraphAttrs,
} from "../prosemirror/paragraphMarkJoin";
import { schema } from "../prosemirror/schema";
import { createEmptyDocument } from "../utils/createDocument";
import { FolioDocxReviewer } from "./headless";

const SOURCE = [
  ["10000001", "Opening clause."],
  ["10000002", "Signed in two copies."],
  ["10000003", "Closing clause."],
] as const;

const source = () => {
  const document = createEmptyDocument();
  document.package.document.content = SOURCE.map(([paraId, text]) => ({
    ...paragraph(text),
    paraId,
  }));
  return createDocx(document);
};

/** Each body paragraph's words, as a saved package reads. */
const textsOf = async (bytes: ArrayBuffer) =>
  (
    await parseDocx(bytes.slice(0), {
      preloadFonts: false,
      detectVariables: false,
    })
  ).package.document.content.map((block) =>
    block.type === "paragraph"
      ? block.content
          .flatMap((item) => (item.type === "run" ? item.content : []))
          .map((leaf) => (leaf.type === "text" ? leaf.text : ""))
          .join("")
      : block.type,
  );

const SOURCE_TEXTS = SOURCE.map(([, text]) => text);

const apply = (
  reviewer: FolioDocxReviewer,
  mode: "tracked-changes" | "suggested",
  operations: FolioDocumentOperation[],
) =>
  reviewer.applyDocumentOperations(
    {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      mode,
      operations,
    },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );

// A suggested paragraph inserted after the first half of a tracked split.
// Rejecting the split joins that half into the suggested paragraph, which must
// not make the source words part of the suggestion.
test("rejecting a split beside a suggested paragraph keeps the split's words", async () => {
  const reviewer = await FolioDocxReviewer.fromBuffer(await source());
  expect(
    apply(reviewer, "tracked-changes", [
      { id: "split", type: "splitBlock", blockId: "10000002", offset: 14 },
    ]).skipped,
  ).toEqual([]);
  expect(
    apply(reviewer, "suggested", [
      {
        id: "proposal",
        type: "insertAfterBlock",
        blockId: "10000002",
        text: "Payment is due in thirty days.",
      },
    ]).skipped,
  ).toEqual([]);
  const split = reviewer
    .getChanges()
    .find(({ type }) => type === "paragraphMarkInserted");
  expect(split).toBeDefined();
  expect(split !== undefined && reviewer.rejectChange(split)).toBe(true);
  // The proposal is held back from the save; the source words are not.
  expect(await textsOf(await reviewer.toBuffer())).toEqual(SOURCE_TEXTS);
  expect(reviewer.rejectSuggestion("proposal")).toBe(true);
  expect(await textsOf(await reviewer.toBuffer())).toEqual(SOURCE_TEXTS);
});

// A suggested paragraph whose own mark another revision holds (the break of a
// paragraph inserted after it, or a deleted break it took over), or that ends
// the body, which carries no added break. Its break is then the free mark
// before it, so rejecting the suggestion, before or after the other revision,
// must take that break out and leave the other one.
type Batch = {
  mode: "tracked-changes" | "suggested";
  operation: FolioDocumentOperation;
};
const SLOT_TAKEN: readonly (readonly Batch[])[] = [
  [
    {
      mode: "suggested",
      operation: {
        id: "op-0",
        type: "insertAfterBlock",
        blockId: "10000002",
        text: "New term",
      },
    },
    {
      mode: "tracked-changes",
      operation: { id: "op-1", type: "deleteBlock", blockId: "10000003" },
    },
    {
      mode: "tracked-changes",
      operation: {
        id: "op-2",
        type: "insertAfterBlock",
        blockId: "10000002",
        text: "Payment due.",
      },
    },
  ],
  [
    {
      mode: "tracked-changes",
      operation: { id: "op-0", type: "deleteBlock", blockId: "10000003" },
    },
    {
      mode: "suggested",
      operation: {
        id: "op-1",
        type: "insertAfterBlock",
        blockId: "10000002",
        text: "New term",
      },
    },
    {
      mode: "tracked-changes",
      operation: {
        id: "op-2",
        type: "insertBeforeBlock",
        blockId: "10000003",
        text: "Payment due.",
      },
    },
  ],
  [
    {
      mode: "suggested",
      operation: {
        id: "op-0",
        type: "insertAfterBlock",
        blockId: "10000003",
        text: "New term",
      },
    },
    {
      mode: "tracked-changes",
      operation: {
        id: "op-1",
        type: "insertAfterBlock",
        blockId: "10000003",
        text: "Payment due.",
      },
    },
  ],
];

const applyBatches = async (bytes: ArrayBuffer, batches: readonly Batch[]) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
  for (const { mode, operation } of batches)
    expect(apply(reviewer, mode, [operation]).skipped).toEqual([]);
  return reviewer;
};

test("a suggested paragraph whose mark another revision holds leaves with its suggestion, whichever is rejected first", async () => {
  const bytes = await source();
  for (const batches of SLOT_TAKEN) {
    const suggestions = batches
      .filter(({ mode }) => mode === "suggested")
      .map(({ operation }) => operation.id);
    // Revision ids differ between reviewers: a change is picked by its place.
    const count = (await applyBatches(bytes, batches)).getChanges().length;
    expect(count).toBeGreaterThan(0);
    for (let index = -1; index < count; index++) {
      const reviewer = await applyBatches(bytes, batches);
      const change = reviewer.getChanges()[index];
      const first = change?.type ?? "suggestion";
      let rejected = true;
      for (const id of index < 0 ? suggestions : [])
        rejected = reviewer.rejectSuggestion(id) && rejected;
      if (index >= 0) {
        rejected = change !== undefined && reviewer.rejectChange(change);
        for (const id of suggestions) reviewer.rejectSuggestion(id);
      }
      for (const left of reviewer.getChanges().toReversed())
        reviewer.rejectChange(left);
      reviewer.rejectAll();
      expect({
        first,
        rejected,
        texts: await textsOf(await reviewer.toBuffer()),
      }).toEqual({ first, rejected: true, texts: SOURCE_TEXTS });
    }
  }
});

// Mostly one paragraph, so the batches meet at its marks.
const blockId = fc.oneof(
  { weight: 3, arbitrary: fc.constant("10000002") },
  { weight: 1, arbitrary: fc.constantFrom("10000001", "10000003") },
);
const words = fc.constantFrom("Payment due.", "New term", "Amended text.");
const operation: fc.Arbitrary<FolioDocumentOperation> = fc.oneof(
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constant("splitBlock" as const),
      blockId,
      offset: fc.integer({ min: 1, max: 12 }),
    }),
  },
  {
    weight: 3,
    arbitrary: fc.record({
      type: fc.constantFrom(
        "insertAfterBlock" as const,
        "insertBeforeBlock" as const,
      ),
      blockId,
      text: words,
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("replaceBlock" as const),
      blockId,
      text: words,
    }),
  },
  {
    weight: 1,
    arbitrary: fc.record({
      type: fc.constant("deleteBlock" as const),
      blockId,
    }),
  },
) as fc.Arbitrary<FolioDocumentOperation>;

type MixedReviewOptions = {
  reviewer: FolioDocxReviewer;
  batches: readonly Batch[];
  picks: readonly number[];
};

const rejectMixedReview = async ({
  reviewer,
  batches,
  picks,
}: MixedReviewOptions) => {
  const suggestions: string[] = [];
  for (const [index, { mode, operation: op }] of batches.entries()) {
    const id = `op-${String(index)}`;
    const result = apply(reviewer, mode, [{ ...op, id }]);
    if (mode === "suggested" && result.applied.length > 0) suggestions.push(id);
  }
  // One change or one suggestion at a time, in the order drawn.
  for (const pick of picks) {
    const changes = reviewer.getChanges();
    if (changes.length === 0 && suggestions.length === 0) break;
    if (pick % 2 === 0 && suggestions.length > 0) {
      const [id] = suggestions.splice(pick % suggestions.length, 1);
      if (id !== undefined) reviewer.rejectSuggestion(id);
      continue;
    }
    const change = changes[pick % Math.max(changes.length, 1)];
    if (change !== undefined) reviewer.rejectChange(change);
  }
  for (const id of suggestions) reviewer.rejectSuggestion(id);
  reviewer.rejectAll();
  expect(await textsOf(await reviewer.toBuffer())).toEqual(SOURCE_TEXTS);
};

test.each(["canonical"] as const)(
  "a suggested split remains rejectable after nearby tracked marks join its anchor (%s)",
  async (session) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
      session,
    });
    await rejectMixedReview({
      reviewer,
      batches: [
        {
          mode: "suggested",
          operation: {
            id: "split",
            type: "splitBlock",
            blockId: "10000002",
            offset: 2,
          },
        },
        {
          mode: "tracked-changes",
          operation: {
            id: "earlier",
            type: "splitBlock",
            blockId: "10000002",
            offset: 1,
          },
        },
        {
          mode: "suggested",
          operation: {
            id: "suggested",
            type: "insertAfterBlock",
            blockId: "10000002",
            text: "Payment due.",
          },
        },
        {
          mode: "tracked-changes",
          operation: {
            id: "tracked",
            type: "insertAfterBlock",
            blockId: "10000002",
            text: "Payment due.",
          },
        },
        {
          mode: "tracked-changes",
          operation: {
            id: "opening",
            type: "splitBlock",
            blockId: "10000001",
            offset: 1,
          },
        },
      ],
      picks: [5, 35_248_361, 2_147_483_645, 0, 0, 0, 0, 0, 0, 0, 0, 0],
    });
  },
);

test.each([1, 2])(
  "proposed splits follow their own marks through absorption (%i splits)",
  async (splitCount) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
      session: "canonical",
    });
    const proposed = [
      {
        id: "middle",
        suggestionId: "proposal",
        type: "splitBlock",
        blockId: "10000002",
        offset: 2,
      },
      {
        id: "closing",
        suggestionId: "proposal",
        type: "splitBlock",
        blockId: "10000003",
        offset: 3,
      },
    ] satisfies FolioDocumentOperation[];
    const staged = proposed.slice(0, splitCount);
    expect(apply(reviewer, "suggested", staged).skipped).toEqual([]);
    expect(
      apply(reviewer, "tracked-changes", [
        { id: "split", type: "splitBlock", blockId: "10000002", offset: 1 },
      ]).skipped,
    ).toEqual([]);
    const deletedBlock = apply(reviewer, "tracked-changes", [
      { id: "delete", type: "deleteBlock", blockId: "10000002" },
    ]);
    expect(deletedBlock.skipped).toEqual([]);

    const checkRestage = async (offset: number) => {
      const records = reviewer.exportPendingSuggestions();
      expect(records).toHaveLength(splitCount);
      const middle = records.find(
        ({ operation: pending }) => pending.id === "middle",
      );
      expect(middle?.operation).toMatchObject({ type: "splitBlock", offset });
      expect(middle?.anchor.paraId).not.toBe("10000002");
      expect(middle).not.toHaveProperty("splitRevisionId");
      if (splitCount === 2)
        expect(
          records.find(({ operation: pending }) => pending.id === "closing")
            ?.operation,
        ).toMatchObject({ type: "splitBlock", blockId: "10000003", offset: 3 });
      const reopened = await FolioDocxReviewer.fromBuffer(
        await reviewer.toBuffer(),
        {
          session: "canonical",
        },
      );
      expect(reopened.loadPendingSuggestions(records)).toEqual(
        staged.map(() => ({
          status: "restaged",
          suggestionId: "proposal",
        })),
      );
    };
    // Reject a tracked deletion with the proposal still live on the successor.
    const deleted = reviewer
      .getChanges()
      .find(({ type }) => type === "deletion");
    expect(deleted).toBeDefined();
    // Check resolution even when the host has not previously exported records.
    const withRestoredText = reviewer.fork();
    const deletionInFork = withRestoredText
      .getChanges()
      .find(({ type }) => type === "deletion");
    expect(
      deletionInFork !== undefined &&
        withRestoredText.rejectChange(deletionInFork),
    ).toBe(true);
    expect(withRestoredText.rejectSuggestion("proposal")).toBe(true);
    expect(await textsOf(await withRestoredText.toBuffer())).toEqual(
      SOURCE_TEXTS,
    );

    await checkRestage(1);
    expect(deleted !== undefined && reviewer.rejectChange(deleted)).toBe(true);
    await checkRestage(2);
    expect(reviewer.rejectSuggestion("proposal")).toBe(true);
    expect(await textsOf(await reviewer.toBuffer())).toEqual(SOURCE_TEXTS);
  },
);

// The first half of a split paragraph, replaced or deleted whole by a
// proposal, with a paragraph proposed after it. Rejecting the split and that
// paragraph leaves the half in a paragraph of another id, and the proposal
// still covers only the half.
test.each([
  {
    proposed: { type: "replaceBlock", blockId: "10000002", text: "New term" },
    accepted: "New termigned in two copies.",
  },
  {
    proposed: { type: "deleteBlock", blockId: "10000002" },
    accepted: "igned in two copies.",
  },
] as const)(
  "a proposal over a whole half ($proposed.type) keeps to its own words once the half is joined",
  async ({ proposed, accepted }) => {
    const reviewer = await FolioDocxReviewer.fromBuffer(await source(), {
      session: "canonical",
    });
    const operations: FolioDocumentOperation[] = [
      { id: "split", type: "splitBlock", blockId: "10000002", offset: 1 },
      {
        id: "beside",
        type: "insertAfterBlock",
        blockId: "10000002",
        text: "Payment due.",
      },
      { ...proposed, id: "proposal" },
    ];
    for (const pending of operations)
      expect(apply(reviewer, "suggested", [pending]).skipped).toEqual([]);
    expect(reviewer.rejectSuggestion("split")).toBe(true);
    expect(reviewer.rejectSuggestion("beside")).toBe(true);

    const records = reviewer.exportPendingSuggestions();
    expect(records.map(({ operation: { type } }) => type)).toEqual([
      "replaceRange",
    ]);
    const bytes = await reviewer.toBuffer();
    expect(await textsOf(bytes)).toEqual(SOURCE_TEXTS);
    const restaged = await FolioDocxReviewer.fromBuffer(bytes, {
      session: "canonical",
    });
    expect(restaged.loadPendingSuggestions(records)).toEqual([
      { status: "restaged", suggestionId: "proposal" },
    ]);
    for (const live of [reviewer, restaged]) {
      const rejected = live.fork();
      expect(rejected.rejectSuggestion("proposal")).toBe(true);
      expect(await textsOf(await rejected.toBuffer())).toEqual(SOURCE_TEXTS);
      expect(live.acceptSuggestion("proposal")).toBe(true);
      live.acceptAll();
      expect(await textsOf(await live.toBuffer())).toEqual([
        SOURCE_TEXTS[0] ?? "",
        accepted,
        SOURCE_TEXTS[2] ?? "",
      ]);
    }
  },
);

test(
  "rejecting any mix of tracked and suggested changes, in any order, gives the source back",
  async () => {
    const bytes = await source();
    await assertProperty(
      fc.asyncProperty(
        fc.array(
          fc.record({
            mode: fc.constantFrom(
              "tracked-changes" as const,
              "suggested" as const,
            ),
            operation,
          }),
          { minLength: 1, maxLength: 5 },
        ),
        fc.array(fc.nat(), { minLength: 12, maxLength: 12 }),
        async (batches, picks) => {
          const reviewer = await FolioDocxReviewer.fromBuffer(bytes.slice(0));
          await rejectMixedReview({ reviewer, batches, picks });
        },
      ),
      { id: "rejected-mark-beside-suggestion-mixed-order", numRuns: 300 },
    );
  },
  propertyTestTimeout(120_000),
);

// Every paragraph attribute has a stated join rule, so a new one cannot reach
// a join without deciding which side it comes from.
test("a join decides every paragraph attribute", () => {
  expect(
    Object.keys(schema.nodes["paragraph"]?.spec.attrs ?? {}).toSorted(),
  ).toEqual([...JOINED_PARAGRAPH_ATTR_NAMES].toSorted());
});

test("a join keeps both paragraphs' boundary records and turns a suggested paragraph into its mark", () => {
  const paragraphType = schema.nodes["paragraph"];
  if (!paragraphType) throw new Error("No paragraph node");
  const first = paragraphType.create(
    {
      paraId: "10000001",
      bookmarks: [{ id: 1, name: "First" }],
      _emptyHyperlinks: [{ offset: 0, href: "https://example.com/a" }],
    },
    schema.text("ab"),
  );
  const suggested = {
    suggestionId: "proposal",
    revisionId: 7,
    author: "Reviewer",
    date: "2026-01-01T00:00:00Z",
  };
  const next = paragraphType.create(
    {
      paraId: "10000002",
      bookmarks: [{ id: 2, name: "Second" }],
      _emptyHyperlinks: [{ offset: 1, href: "https://example.com/b" }],
      _suggestedInsert: suggested,
    },
    schema.text("cd"),
  );
  const joined = joinedParagraphAttrs({
    paragraph: first,
    next,
    between: 2,
    styleResolver: null,
  });
  expect(joined["paraId"]).toBe("10000002");
  expect(joined["bookmarks"]).toEqual([
    { id: 1, name: "First" },
    { id: 2, name: "Second" },
  ]);
  expect(joined["_emptyHyperlinks"]).toEqual([
    { offset: 0, href: "https://example.com/a" },
    { offset: 5, href: "https://example.com/b" },
  ]);
  expect(joined["_suggestedInsert"]).toBeNull();
  expect(joined["pPrMark"]).toEqual({
    kind: "ins",
    info: {
      id: 7,
      author: "Reviewer",
      date: "2026-01-01T00:00:00Z",
      provenance: "suggested",
      suggestionId: "proposal",
    },
  });
  // Both paragraphs one suggestion's: the joined one still is.
  const both = joinedParagraphAttrs({
    paragraph: paragraphType.create(
      { _suggestedInsert: suggested },
      schema.text("ab"),
    ),
    next,
    styleResolver: null,
  });
  expect(both["_suggestedInsert"]).toEqual(suggested);
  expect(both["pPrMark"]).toBeNull();
});
