/**
 * Every options object the reviewer's edit and review entries take is held
 * to exactly its type: an unknown key, a missing required key or a value
 * outside its domain is refused before anything changes, and every valid
 * combination passes as it is.
 */

import { describe, expect, test } from "bun:test";

import { MAX_REVISION_ID } from "@stll/docx-core/model";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  InvalidFolioDocumentOperationBatchError,
} from "../document-operations";
import { ensureParaIds } from "../docx/ensureParaIds";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import {
  assertFolioOptions,
  type FolioOptionsSpec,
  InvalidFolioOptionsError,
} from "../strict-options";
import { applyFolioAIEditsToBuffer, FolioDocxReviewer } from "./headless";
import * as reviewerOptions from "./reviewerOptions";
import {
  ACCEPT_SUGGESTION_OPTIONS,
  APPLY_AI_EDITS_TO_BUFFER_OPTIONS,
  APPLY_DOCUMENT_OPERATIONS_OPTIONS,
  APPLY_DOCUMENT_OPERATIONS_TO_STORY_OPTIONS,
  APPLY_OPERATIONS_OPTIONS,
  DELETE_COMMENTS_OPTIONS,
  MATCH_STORY_TABLE_GEOMETRY_OPTIONS,
  REAUTHOR_OPTIONS,
  REJECT_ALL_OPTIONS,
  REJECT_CHANGE_OPTIONS,
  REJECT_CHANGES_OPTIONS,
  REPLY_OPTIONS,
  RESOLVE_COMMENT_OPTIONS,
  RESOLVE_REVIEWED_STORY_OPTIONS,
  REVIEWER_OPTIONS,
  SAVE_OPTIONS,
} from "./reviewerOptions";

const PARAGRAPHS = ["First clause.", "Second clause."];

const openBytes = async (): Promise<ArrayBuffer> => {
  const { docx } = await ensureParaIds(
    new Uint8Array(await createDocx(fromMarkdown(PARAGRAPHS.join("\n\n")))),
  );
  return new Uint8Array(docx).buffer;
};

const open = async (): Promise<FolioDocxReviewer> =>
  FolioDocxReviewer.fromBuffer(await openBytes(), { author: "Reviewer" });

const STAMP = { date: "2026-01-02T03:04:05Z", idSeed: 100 };

const batchFor = (reviewer: FolioDocxReviewer) => {
  const first = reviewer.snapshot().blocks.at(0);
  if (first === undefined) throw new Error("Missing fixture paragraph");
  return {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: "direct" as const,
    operations: [
      {
        id: "edit",
        type: "replaceInBlock" as const,
        blockId: first.id,
        find: "First",
        replace: "Opening",
      },
    ],
  };
};

/** A value no rule admits. */
const FOREIGN = Symbol("foreign");

type EntryCase = {
  spec: FolioOptionsSpec;
  /** Valid values per field; each field's first value is its default sample. */
  samples: (reviewer: FolioDocxReviewer) => Record<string, readonly unknown[]>;
  /** Call the entry as an untyped caller would. */
  call: (reviewer: FolioDocxReviewer, options: unknown) => unknown;
};

const sampleSnapshot = (reviewer: FolioDocxReviewer) => reviewer.snapshot();

const applySamples = (reviewer: FolioDocxReviewer) => ({
  undefinedReferences: ["refuse", "keep"],
  snapshot: [sampleSnapshot(reviewer)],
  revisionStamp: [STAMP],
  wordDiff: [{}, { granularity: "word" }, { granularity: "character" }],
});

const ENTRY_CASES: readonly EntryCase[] = [
  {
    spec: REVIEWER_OPTIONS,
    samples: () => ({
      author: ["Reviewer"],
      password: ["secret"],
      reservedRevisionIds: [[1, 3]],
      session: ["canonical"],
    }),
    call: async (_reviewer, options) =>
      Reflect.apply(FolioDocxReviewer.fromBuffer, FolioDocxReviewer, [
        await openBytes(),
        options,
      ]),
  },
  {
    spec: APPLY_OPERATIONS_OPTIONS,
    samples: (reviewer) => ({
      ...applySamples(reviewer),
      mode: ["direct", "tracked-changes", "suggested"],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.applyOperations, reviewer, [
        batchFor(reviewer).operations,
        options,
      ]),
  },
  {
    spec: APPLY_DOCUMENT_OPERATIONS_OPTIONS,
    samples: applySamples,
    call: (reviewer, options) =>
      Reflect.apply(reviewer.applyDocumentOperations, reviewer, [
        batchFor(reviewer),
        options,
      ]),
  },
  {
    spec: APPLY_DOCUMENT_OPERATIONS_TO_STORY_OPTIONS,
    samples: (reviewer) => ({
      ...applySamples(reviewer),
      story: [{ type: "main" }],
      batch: [batchFor(reviewer)],
      tableTemplates: [new Map()],
      replacementBackground: ["clear", "keep"],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.applyDocumentOperationsToStory, reviewer, [
        options,
      ]),
  },
  {
    spec: REJECT_CHANGE_OPTIONS,
    samples: () => ({ mode: ["direct", "tracked"], date: [STAMP.date] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.rejectChange, reviewer, [1, options]),
  },
  {
    spec: REJECT_CHANGES_OPTIONS,
    samples: () => ({ mode: ["direct", "tracked"], date: [STAMP.date] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.rejectChanges, reviewer, [[1], options]),
  },
  {
    spec: REJECT_ALL_OPTIONS,
    samples: () => ({ mode: ["direct", "tracked"], date: [STAMP.date] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.rejectAll, reviewer, [options]),
  },
  {
    spec: ACCEPT_SUGGESTION_OPTIONS,
    samples: () => ({ author: ["Reviewer"] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.acceptSuggestion, reviewer, ["none", options]),
  },
  {
    spec: RESOLVE_COMMENT_OPTIONS,
    samples: () => ({ resolved: [true, false] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.resolveComment, reviewer, ["1", options]),
  },
  {
    spec: REPLY_OPTIONS,
    samples: () => ({
      text: ["Agreed."],
      author: ["Reviewer"],
      initials: ["R"],
      date: [STAMP.date],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.replyTo, reviewer, [1, options]),
  },
  {
    spec: REAUTHOR_OPTIONS,
    samples: () => ({ author: ["Reviewer"], date: [STAMP.date] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.reauthorChanges, reviewer, [[], options]),
  },
  {
    spec: DELETE_COMMENTS_OPTIONS,
    samples: () => ({ ids: [[], [1]], author: ["Reviewer"] }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.deleteComments, reviewer, [options]),
  },
  {
    spec: RESOLVE_REVIEWED_STORY_OPTIONS,
    samples: () => ({
      story: [
        { type: "main" },
        { type: "header", relationshipId: "rId9" },
        { type: "footnote", noteId: 1 },
      ],
      view: ["original", "final"],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.resolveReviewedStory, reviewer, [options]),
  },
  {
    spec: MATCH_STORY_TABLE_GEOMETRY_OPTIONS,
    samples: () => ({
      story: [{ type: "main" }],
      targetTables: [new Map()],
      pairings: [
        [],
        [
          {
            base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
            target: { tableIndex: 0, rowIndex: 0, cellIndex: 1 },
          },
        ],
      ],
      revisionStamp: [STAMP],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.matchStoryTableGeometry, reviewer, [options]),
  },
  {
    spec: SAVE_OPTIONS,
    samples: () => ({
      repack: ["allow", "refuse"],
      reviewHistory: ["keep", "omit"],
    }),
    call: (reviewer, options) =>
      Reflect.apply(reviewer.save, reviewer, [options]),
  },
  {
    spec: APPLY_AI_EDITS_TO_BUFFER_OPTIONS,
    samples: (reviewer) => ({
      author: ["Reviewer"],
      mode: ["direct", "tracked-changes", "suggested"],
      snapshot: [sampleSnapshot(reviewer)],
      session: ["canonical"],
    }),
    call: async (_reviewer, options) =>
      Reflect.apply(applyFolioAIEditsToBuffer, undefined, [
        await openBytes(),
        [],
        options,
      ]),
  },
];

const isSpec = (value: unknown): value is FolioOptionsSpec =>
  typeof value === "object" &&
  value !== null &&
  "entry" in value &&
  "fields" in value;

const requiredKeys = (spec: FolioOptionsSpec): string[] =>
  Object.entries(spec.fields)
    .filter(([, { presence }]) => presence === "required")
    .map(([key]) => key);

/** The smallest valid options: every required field at its first sample. */
const minimal = (
  spec: FolioOptionsSpec,
  samples: Record<string, readonly unknown[]>,
): Record<string, unknown> =>
  Object.fromEntries(
    requiredKeys(spec).map((key) => [key, samples[key]?.at(0)]),
  );

/**
 * Every valid options object the samples span: each subset of the optional
 * fields, each field at every sample value, over the required minimum.
 * Combinations a spec's own cross-field rule refuses are left out.
 */
const validCombinations = (
  spec: FolioOptionsSpec,
  samples: Record<string, readonly unknown[]>,
): Record<string, unknown>[] => {
  const base = minimal(spec, samples);
  let combinations: Record<string, unknown>[] = [base];
  for (const [key, { presence }] of Object.entries(spec.fields)) {
    const values = samples[key] ?? [];
    const next: Record<string, unknown>[] = [];
    for (const combination of combinations) {
      if (presence === "optional") next.push(combination);
      for (const value of values) next.push({ ...combination, [key]: value });
    }
    combinations = next;
  }
  return combinations.filter(
    (combination) => (spec.refine?.(combination) ?? null) === null,
  );
};

const refusalOf = async (
  run: () => unknown,
): Promise<InvalidFolioOptionsError> => {
  try {
    await run();
  } catch (error) {
    if (InvalidFolioOptionsError.is(error)) return error;
    throw error;
  }
  throw new Error("expected the options to be refused");
};

describe("reviewer options", () => {
  test("every spec in reviewerOptions has an entry case, and every case a spec", () => {
    // Every export, read as the unknown values the guard sorts.
    const exports: readonly unknown[] = Object.values(reviewerOptions);
    const declared = exports
      .filter(isSpec)
      .map(({ entry }) => entry)
      .sort();
    const exercised = ENTRY_CASES.map(({ spec }) => spec.entry).sort();
    expect(exercised).toEqual(declared);
  });

  test.each([
    null,
    [],
    {},
    { base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 } },
    {
      base: { tableIndex: 0, rowIndex: 0 },
      target: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
    },
    {
      base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      target: { tableIndex: 0, rowIndex: 0, cellIndex: "0" },
    },
    {
      base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      target: { tableIndex: 0, rowIndex: 0, cellIndex: -1 },
    },
    {
      base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      target: { tableIndex: 0, rowIndex: 0, cellIndex: 0, column: 0 },
    },
    {
      base: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      target: { tableIndex: 0, rowIndex: 0, cellIndex: 0 },
      source: 0,
    },
  ])(
    "refuses a pairing that is not two cell coordinates: %j",
    async (pairing) => {
      const refusal = await refusalOf(() =>
        assertFolioOptions(MATCH_STORY_TABLE_GEOMETRY_OPTIONS, {
          targetTables: new Map(),
          pairings: [pairing],
          revisionStamp: STAMP,
        }),
      );
      expect(refusal.path).toBe("$.pairings");
    },
  );

  test("refuses a pairing list with a hole", async () => {
    const refusal = await refusalOf(() =>
      assertFolioOptions(MATCH_STORY_TABLE_GEOMETRY_OPTIONS, {
        targetTables: new Map(),
        pairings: Object.assign([], { length: 1 }),
        revisionStamp: STAMP,
      }),
    );
    expect(refusal.path).toBe("$.pairings");
  });

  test("every field has a sample, and no sample names a field the spec lacks", async () => {
    const reviewer = await open();
    for (const { spec, samples } of ENTRY_CASES) {
      expect(Object.keys(samples(reviewer)).sort()).toEqual(
        Object.keys(spec.fields).sort(),
      );
    }
  });

  for (const { spec, samples, call } of ENTRY_CASES) {
    describe(spec.entry, () => {
      test("accepts every valid combination unchanged", async () => {
        const reviewer = await open();
        for (const combination of validCombinations(spec, samples(reviewer))) {
          const before = Object.entries(combination);
          Object.freeze(combination);
          expect(() => assertFolioOptions(spec, combination)).not.toThrow();
          // Same keys, and each value the very object that was passed.
          const after = Object.entries(combination);
          expect(after.length).toBe(before.length);
          for (const [index, [key, value]] of after.entries()) {
            expect(before[index]?.[0]).toBe(key);
            expect(before[index]?.[1]).toBe(value);
          }
        }
      });

      test("the entry takes valid options", async () => {
        const reviewer = await open();
        const valid = validCombinations(spec, samples(reviewer)).at(0);
        if (valid === undefined) throw new Error("No valid combination");
        try {
          await call(reviewer, valid);
        } catch (error) {
          // The entry may refuse the request itself; never its options.
          expect(InvalidFolioOptionsError.is(error)).toBe(false);
        }
      });

      test("refuses an unknown key and leaves the document as it was", async () => {
        const reviewer = await open();
        const text = reviewer.getContentAsText();
        const options = {
          ...minimal(spec, samples(reviewer)),
          unexpectedOption: true,
        };
        const refusal = await refusalOf(() => call(reviewer, options));
        expect(refusal.entry).toBe(spec.entry);
        expect(refusal.path).toBe("$.unexpectedOption");
        expect(refusal.message).toContain("expected only");
        expect(reviewer.getContentAsText()).toBe(text);
        expect(reviewer.getChanges()).toEqual([]);
      });

      test("refuses a value outside each field's domain", async () => {
        const reviewer = await open();
        const valid = minimal(spec, samples(reviewer));
        for (const key of Object.keys(spec.fields)) {
          const refusal = await refusalOf(() =>
            call(reviewer, { ...valid, [key]: FOREIGN }),
          );
          expect(refusal.path).toBe(`$.${key}`);
          expect(refusal.reason).toStartWith("expected ");
        }
      });

      test("refuses each missing required field", async () => {
        const reviewer = await open();
        const valid = minimal(spec, samples(reviewer));
        for (const key of requiredKeys(spec)) {
          const rest = Object.fromEntries(
            Object.entries(valid).filter(([field]) => field !== key),
          );
          const refusal = await refusalOf(() => call(reviewer, rest));
          expect(refusal.path).toBe(`$.${key}`);
          expect(refusal.reason).toStartWith("required; expected ");
        }
      });

      test("refuses a non-object", async () => {
        const reviewer = await open();
        for (const value of [null, [], "options", 1]) {
          const refusal = await refusalOf(() => call(reviewer, value));
          expect(refusal.path).toBe("$");
        }
      });
    });
  }
});

describe("FolioDocxReviewer.applyDocumentOperations", () => {
  test("refuses mode in the options and says where it belongs", async () => {
    const reviewer = await open();
    const text = reviewer.getContentAsText();
    const { mode, ...batch } = batchFor(reviewer);
    const options = { undefinedReferences: "refuse", mode };
    const refusal = await refusalOf(() =>
      Reflect.apply(reviewer.applyDocumentOperations, reviewer, [
        batch,
        options,
      ]),
    );
    expect(refusal.path).toBe("$.mode");
    expect(refusal.message).toContain("mode belongs in the batch");
    expect(reviewer.getContentAsText()).toBe(text);
    expect(reviewer.getChanges()).toEqual([]);
  });

  test("names the batch for every batch field passed among the options", async () => {
    const reviewer = await open();
    const batch = batchFor(reviewer);
    const fields = {
      version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
      operations: batch.operations,
      mode: "tracked-changes",
      atomic: true,
      dryRun: true,
      precondition: { documentVersion: "v1" },
      existingRevisions: "refuse-cross-author",
    };
    for (const [key, value] of Object.entries(fields)) {
      const calls = [
        () =>
          Reflect.apply(reviewer.applyDocumentOperations, reviewer, [
            batch,
            { undefinedReferences: "refuse", [key]: value },
          ]),
        () =>
          Reflect.apply(reviewer.applyDocumentOperationsToStory, reviewer, [
            {
              undefinedReferences: "refuse",
              story: { type: "main" },
              batch,
              [key]: value,
            },
          ]),
      ];
      // `applyOperations` takes `mode` itself and builds the batch around it.
      if (key !== "mode")
        calls.push(() =>
          Reflect.apply(reviewer.applyOperations, reviewer, [
            batch.operations,
            { undefinedReferences: "refuse", [key]: value },
          ]),
        );
      for (const call of calls) {
        const refusal = await refusalOf(call);
        expect(refusal.path).toBe(`$.${key}`);
        expect(refusal.message).toContain(`${key} belongs in the batch`);
      }
    }
    expect(reviewer.getContentAsText()).toContain("First clause.");
    expect(reviewer.getChanges()).toEqual([]);
  });

  test("applies the same batch in the mode the batch states", async () => {
    const reviewer = await open();
    const result = reviewer.applyDocumentOperations(batchFor(reviewer), {
      undefinedReferences: "refuse",
    });
    expect(result.skipped).toEqual([]);
    expect(reviewer.getContentAsText()).toContain("Opening clause.");
    expect(reviewer.getChanges()).toEqual([]);
  });

  test("the batch keeps its own refusal for a key the batch does not take", async () => {
    const reviewer = await open();
    const batch = { ...batchFor(reviewer), undefinedReferences: "refuse" };
    expect(() =>
      Reflect.apply(reviewer.applyDocumentOperations, reviewer, [
        batch,
        { undefinedReferences: "refuse" },
      ]),
    ).toThrow(InvalidFolioDocumentOperationBatchError);
  });
});

describe("FolioDocxReviewer.rejectChange", () => {
  test("refuses a date without a tracked rejection", async () => {
    const reviewer = await open();
    const refusal = await refusalOf(() =>
      Reflect.apply(reviewer.rejectChange, reviewer, [1, { date: STAMP.date }]),
    );
    expect(refusal.path).toBe("$.date");
    expect(refusal.message).toContain('pass mode: "tracked"');
  });
});

describe("FolioDocxReviewer.deleteComments", () => {
  test("refuses a selector naming both ids and author, or neither", async () => {
    const reviewer = await open();
    for (const selector of [{ ids: [1], author: "Reviewer" }, {}]) {
      const refusal = await refusalOf(() =>
        Reflect.apply(reviewer.deleteComments, reviewer, [selector]),
      );
      expect(refusal.path).toBe("$");
    }
  });
});

const sparseIds: number[] = [];
sparseIds[1] = 2;

test("comment ids must not contain holes", async () => {
  const reviewer = await open();
  const refusal = await refusalOf(() =>
    reviewer.deleteComments({ ids: sparseIds }),
  );
  expect(refusal.path).toBe("$.ids");
});

test("revision reservations must fit the OOXML id space", async () => {
  const buffer = await openBytes();
  for (const reservedRevisionIds of [
    [-1],
    [1.5],
    [Number.NaN],
    [Number.POSITIVE_INFINITY],
    [MAX_REVISION_ID + 1],
    sparseIds,
  ]) {
    const refusal = await refusalOf(() =>
      FolioDocxReviewer.fromBuffer(buffer, { reservedRevisionIds }),
    );
    expect(refusal.path).toBe("$.reservedRevisionIds");
  }
});

for (const reserved of [[], [5], [1, 3, MAX_REVISION_ID]]) {
  test(`automatic revision ids survive decisions, forks and host reopen with ${JSON.stringify(reserved)}`, async () => {
    const seen = new Set(reserved);
    let reviewer = await FolioDocxReviewer.fromBuffer(await openBytes(), {
      reservedRevisionIds: reserved,
    });
    for (const phase of ["original", "same", "fork", "reopen"]) {
      if (phase === "fork") reviewer = reviewer.fork();
      if (phase === "reopen")
        reviewer = await FolioDocxReviewer.fromBuffer(
          await reviewer.toBuffer(),
          {
            reservedRevisionIds: [...seen],
          },
        );
      const batch = { ...batchFor(reviewer), mode: "tracked-changes" as const };
      const fresh = reviewer
        .fork()
        .applyDocumentOperations(batch, { undefinedReferences: "refuse" });
      const preview = reviewer.applyDocumentOperations(
        { ...batch, dryRun: true },
        { undefinedReferences: "refuse" },
      );
      const result = reviewer.applyDocumentOperations(batch, {
        undefinedReferences: "refuse",
      });
      expect(result.status).toBe("committed");
      expect(preview.status).toBe("previewed");
      expect(result.applied).toEqual(fresh.applied);
      for (const id of seen) expect(reviewer.acceptChange(id)).toBe(false);
      const changes = reviewer.getChanges();
      expect(changes).toHaveLength(2);
      for (const { id } of changes) {
        expect(seen.has(id)).toBe(false);
        seen.add(id);
      }
      reviewer.rejectAll();
      expect(reviewer.getChanges()).toEqual([]);
      for (const change of changes)
        expect(reviewer.acceptChange(change)).toBe(false);
    }
  });
}

for (const stage of ["undo", "accept", "reopen then accept"]) {
  test(`automatic revision ids follow explicit stamps after ${stage}`, async () => {
    let reviewer = await open();
    const batch = { ...batchFor(reviewer), mode: "tracked-changes" as const };
    const first = reviewer.applyDocumentOperations(batch, {
      revisionStamp: STAMP,
      undefinedReferences: "refuse",
    });
    const issued = reviewer.getChanges().map(({ id }) => id);
    expect(issued).toHaveLength(2);
    expect(issued).toContain(STAMP.idSeed);
    if (stage === "undo") {
      if (!first.undoHandle) throw new Error("Missing undo handle");
      expect(reviewer.undoDocumentOperations(first.undoHandle).status).toBe(
        "undone",
      );
    } else {
      if (stage === "reopen then accept")
        reviewer = await FolioDocxReviewer.fromBuffer(
          await reviewer.toBuffer(),
        );
      reviewer.acceptAll();
    }
    expect(reviewer.getChanges()).toEqual([]);
    const followup = batchFor(reviewer);
    for (const operation of followup.operations) {
      operation.find = stage === "undo" ? "First" : "Opening";
      operation.replace = "New";
    }
    const result = reviewer.applyDocumentOperations(
      { ...followup, mode: "tracked-changes" },
      { undefinedReferences: "refuse" },
    );
    expect(result.status).toBe("committed");
    const changes = reviewer.getChanges();
    expect(changes).toHaveLength(2);
    for (const change of changes)
      expect(change.id).toBeGreaterThan(Math.max(...issued));
  });
}
