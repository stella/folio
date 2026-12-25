/**
 * Contract-level batch-vs-single-call replay comparator (`expectBatchEqualsReplay`).
 *
 * Delegates listed-order replay to the single oracle in `./contract-replay`,
 * then compares:
 * - applied and skipped operation ids with exact skip reasons;
 * - per-operation `paragraphIdentity` receipts (with created ids matched by
 *   correspondence);
 * - the full `toDocument()` across all stories (body, headers, footers,
 *   footnotes, endnotes, comments, numbering, styles, settings) with only
 *   allocated ids/stamps normalized by correspondence: live, after accepting
 *   all, and after rejecting all;
 * - per-operation revision/suggestion ownership: accepting or rejecting ONE
 *   operation's revisions (or suggestion) on forks leaves the same document on
 *   both sides;
 * - atomic batches: when replay skips, every operation is skipped (non-failing
 *   ops with `atomicBatchRejected`) and the document is untouched.
 *
 * Uses only the public `FolioDocxReviewer` surface (`@stll/folio-core/server`).
 */

import { panic } from "better-result";
import { expect } from "bun:test";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIEditSnapshot,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
  FolioDocxReviewer,
  type FolioEditableDocumentStoryHandle,
} from "@stll/folio-core/server";

import { replayInListedOrder } from "../../../../test/consumer-scenarios/support/contract-replay";

const idKey = (id: string): string => id.toUpperCase();

type ParagraphIdentity = NonNullable<
  FolioDocumentOperationResult["applied"][number]["paragraphIdentity"]
>;

export type ExpectBatchEqualsReplayOptions = {
  bytes: ArrayBuffer | Uint8Array;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  author?: string;
  atomic?: boolean;
};

const toBuffer = (bytes: ArrayBuffer | Uint8Array): ArrayBuffer =>
  new Uint8Array(bytes).slice().buffer;

const snapshotOf = (
  reviewer: FolioDocxReviewer,
  story?: FolioEditableDocumentStoryHandle,
): FolioAIEditSnapshot => {
  if (story === undefined || story.type === "main") {
    return reviewer.snapshot();
  }
  const snap = reviewer.snapshotStory(story);
  if (snap === null) {
    throw new Error(`Missing story snapshot: ${JSON.stringify(story)}`);
  }
  return snap;
};

const applyTo = (
  reviewer: FolioDocxReviewer,
  options: {
    mode: FolioDocumentOperationMode;
    operations: readonly FolioDocumentOperation[];
    atomic?: boolean;
    story?: FolioEditableDocumentStoryHandle;
    revisionStamp?: { date: string; idSeed: number };
  },
): FolioDocumentOperationResult => {
  const snapshot = snapshotOf(reviewer, options.story);
  const batch = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: options.mode,
    ...(options.atomic === undefined ? {} : { atomic: options.atomic }),
    operations: [...options.operations],
  };
  const stamp =
    options.revisionStamp === undefined
      ? {}
      : { revisionStamp: options.revisionStamp };
  return options.story === undefined || options.story.type === "main"
    ? reviewer.applyDocumentOperations(batch, {
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      })
    : reviewer.applyDocumentOperationsToStory({
        story: options.story,
        batch,
        snapshot,
        undefinedReferences: "refuse",
        ...stamp,
      });
};

type BaselineIds = {
  paraIds: Set<string>;
  revIds: Set<number>;
  commentIds: Set<string>;
  bookmarkIds: Set<string>;
  numIds: Set<number>;
  abstractNumIds: Set<number>;
};

const isPlainObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" &&
  value !== null &&
  !Array.isArray(value) &&
  !(value instanceof Map) &&
  !(value instanceof Set) &&
  !(value instanceof Date) &&
  !(value instanceof Uint8Array) &&
  !(value instanceof ArrayBuffer);

const isRevisionInfo = (obj: Record<string, unknown>): boolean =>
  typeof obj["id"] === "number" && typeof obj["author"] === "string";

const isCommentAnchorType = (type: unknown): boolean =>
  type === "commentRangeStart" ||
  type === "commentRangeEnd" ||
  type === "commentReference";

const isBookmarkType = (type: unknown): boolean =>
  type === "bookmarkStart" || type === "bookmarkEnd";

const collectBaselineIds = (doc: unknown): BaselineIds => {
  const baseline: BaselineIds = {
    paraIds: new Set(),
    revIds: new Set(),
    commentIds: new Set(),
    bookmarkIds: new Set(),
    numIds: new Set(),
    abstractNumIds: new Set(),
  };

  const walk = (value: unknown, parentKey?: string): void => {
    if (value === null || value === undefined || typeof value !== "object") {
      return;
    }
    if (value instanceof Map) {
      for (const v of value.values()) walk(v);
      return;
    }
    if (value instanceof Set) {
      for (const v of value) walk(v);
      return;
    }
    if (Array.isArray(value)) {
      for (const item of value) walk(item, parentKey);
      return;
    }
    if (!isPlainObject(value)) return;

    const inComment = parentKey === "comments";
    const revInfo = isRevisionInfo(value);
    const commentAnchor = isCommentAnchorType(value["type"]);
    const bookmark = isBookmarkType(value["type"]);

    for (const [k, v] of Object.entries(value)) {
      if (k === "originalBuffer" || k === "readerCaptures") continue;
      if ((k === "paraId" || k === "paraIdParent") && typeof v === "string") {
        baseline.paraIds.add(idKey(v));
      } else if (revInfo && k === "id" && typeof v === "number") {
        baseline.revIds.add(v);
      } else if (
        (inComment || commentAnchor) &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        baseline.commentIds.add(String(v));
      } else if (
        bookmark &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        baseline.bookmarkIds.add(String(v));
      } else if (k === "numId" && typeof v === "number") {
        baseline.numIds.add(v);
      } else if (k === "abstractNumId" && typeof v === "number") {
        baseline.abstractNumIds.add(v);
      } else {
        walk(v, k);
      }
    }
  };

  walk(doc);
  return baseline;
};

/**
 * Normalize a full `Document` (all stories, styles, numbering, comments,
 * sections, runs, tables, revisions) for structural equality comparison.
 *
 * Only engine-allocated identifiers and timestamps are replaced by
 * first-appearance correspondence:
 * - non-original `paraId` / `paraIdParent`
 * - non-original revision `info.id`, `resolvesWith`, `takenOverMark`
 * - non-original comment ids, bookmark ids, `numId`, `abstractNumId`
 * - `date` on revision info / comments, `textId`, `rsid*`, new `nsid`/`tmpl`
 *
 * Every semantic property (text, run formatting, links, paragraph properties,
 * table/cell properties, section properties, pending revisions, comments,
 * numbering definitions, headers, footers, footnotes, endnotes) is preserved.
 */
export const normalizeDocumentForComparison = (
  doc: unknown,
  baseline: BaselineIds,
): unknown => {
  const paraMap = new Map<string, string>();
  const revMap = new Map<number, string>();
  const commentMap = new Map<string, string>();
  const bookmarkMap = new Map<string, string>();
  const numMap = new Map<number, string>();
  const absNumMap = new Map<number, string>();

  const mapPara = (id: string): string => {
    const key = idKey(id);
    if (baseline.paraIds.has(key)) return key;
    let alias = paraMap.get(key);
    if (alias === undefined) {
      alias = `new-p-${String(paraMap.size)}`;
      paraMap.set(key, alias);
    }
    return alias;
  };

  const mapRev = (id: number): number | string => {
    if (baseline.revIds.has(id)) return id;
    let alias = revMap.get(id);
    if (alias === undefined) {
      alias = `new-rev-${String(revMap.size)}`;
      revMap.set(id, alias);
    }
    return alias;
  };

  const mapComment = (id: number | string): string => {
    const key = String(id);
    if (baseline.commentIds.has(key)) return key;
    let alias = commentMap.get(key);
    if (alias === undefined) {
      alias = `new-c-${String(commentMap.size)}`;
      commentMap.set(key, alias);
    }
    return alias;
  };

  const mapBookmark = (id: number | string): string => {
    const key = String(id);
    if (baseline.bookmarkIds.has(key)) return key;
    let alias = bookmarkMap.get(key);
    if (alias === undefined) {
      alias = `new-bm-${String(bookmarkMap.size)}`;
      bookmarkMap.set(key, alias);
    }
    return alias;
  };

  const mapNum = (id: number): number | string => {
    if (baseline.numIds.has(id)) return id;
    let alias = numMap.get(id);
    if (alias === undefined) {
      alias = `new-num-${String(numMap.size)}`;
      numMap.set(id, alias);
    }
    return alias;
  };

  const mapAbsNum = (id: number): number | string => {
    if (baseline.abstractNumIds.has(id)) return id;
    let alias = absNumMap.get(id);
    if (alias === undefined) {
      alias = `new-abs-${String(absNumMap.size)}`;
      absNumMap.set(id, alias);
    }
    return alias;
  };

  const normalize = (value: unknown, parentKey?: string): unknown => {
    if (value === null || value === undefined || typeof value !== "object") {
      return value;
    }
    if (value instanceof Date) return "<date>";
    if (value instanceof Uint8Array) return { bytes: value.byteLength };
    if (value instanceof ArrayBuffer) return { bytes: value.byteLength };
    if (value instanceof Map) {
      return [...value.entries()]
        .toSorted(([a], [b]) => String(a).localeCompare(String(b)))
        .map(([k, v]) => [k, normalize(v)]);
    }
    if (value instanceof Set) {
      return [...value].map((v) => normalize(v));
    }
    if (Array.isArray(value)) {
      return value.map((item) => normalize(item, parentKey));
    }
    if (!isPlainObject(value)) return value;

    // A key in a cut record's lineage names a record like its own id does.
    if (value["space"] === "revision" && typeof value["id"] === "number")
      return { ...value, id: mapRev(value["id"]) };

    const inComment = parentKey === "comments";
    const revInfo = isRevisionInfo(value);
    const commentAnchor = isCommentAnchorType(value["type"]);
    const bookmark = isBookmarkType(value["type"]);
    const isNewAbstractNum =
      typeof value["abstractNumId"] === "number" &&
      !baseline.abstractNumIds.has(value["abstractNumId"]);

    const out: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(value)) {
      if (v === undefined) continue;
      if (k === "originalBuffer" || k === "readerCaptures") continue;
      if (k.startsWith("rsid")) continue;
      if (k === "textId" && typeof v === "string") {
        out[k] = "<textId>";
        continue;
      }
      if ((k === "paraId" || k === "paraIdParent") && typeof v === "string") {
        out[k] = mapPara(v);
        continue;
      }
      if (revInfo && k === "id" && typeof v === "number") {
        out[k] = mapRev(v);
        continue;
      }
      if ((revInfo || inComment) && k === "date" && typeof v === "string") {
        out[k] = "<date>";
        continue;
      }
      if (k === "resolvesWith") {
        if (typeof v === "number") {
          out[k] = mapRev(v);
        } else if (isPlainObject(v)) {
          const rw: Record<string, unknown> = {};
          for (const [rk, rv] of Object.entries(v)) {
            if (rv === undefined) continue;
            if (
              (rk === "value" || rk === "takenOverMark") &&
              typeof rv === "number"
            ) {
              rw[rk] = mapRev(rv);
            } else {
              rw[rk] = normalize(rv, rk);
            }
          }
          out[k] = rw;
        } else {
          out[k] = normalize(v, k);
        }
        continue;
      }
      if (k === "takenOverMark" && typeof v === "number") {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (k === "destinationMark" ||
          k === "fromRevision" ||
          k === "toRevision") &&
        typeof v === "number"
      ) {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (k === "emptyOwner" || k === "destination" || k === "source") &&
        typeof v === "string"
      ) {
        out[k] = mapPara(v);
        continue;
      }
      if (
        (k === "revisionIds" || k === "rows" || k === "blockers") &&
        Array.isArray(v) &&
        v.every((item) => typeof item === "number")
      ) {
        out[k] = v.map((id) => mapRev(id));
        continue;
      }
      if (
        k === "revisions" &&
        Array.isArray(v) &&
        v.every(
          (row) =>
            Array.isArray(row) && row.every((item) => typeof item === "number"),
        )
      ) {
        out[k] = v.map((row) =>
          Array.isArray(row)
            ? row.map((id) => (typeof id === "number" ? mapRev(id) : id))
            : row,
        );
        continue;
      }
      if (
        k === "paragraphs" &&
        Array.isArray(v) &&
        v.every(
          (row) =>
            Array.isArray(row) && row.every((item) => typeof item === "string"),
        )
      ) {
        out[k] = v.map((row) =>
          Array.isArray(row)
            ? row.map((id) => (typeof id === "string" ? mapPara(id) : id))
            : row,
        );
        continue;
      }
      if (
        k === "id" &&
        typeof v === "number" &&
        ("geometryChange" in value ||
          "columns" in value ||
          parentKey === "gridChange")
      ) {
        out[k] = mapRev(v);
        continue;
      }
      if (
        (inComment || commentAnchor) &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        out[k] = mapComment(v);
        continue;
      }
      if (
        bookmark &&
        k === "id" &&
        (typeof v === "number" || typeof v === "string")
      ) {
        out[k] = mapBookmark(v);
        continue;
      }
      if (k === "numId" && typeof v === "number") {
        out[k] = mapNum(v);
        continue;
      }
      if (k === "abstractNumId" && typeof v === "number") {
        out[k] = mapAbsNum(v);
        continue;
      }
      if (
        isNewAbstractNum &&
        (k === "nsid" || k === "tmpl") &&
        typeof v === "string"
      ) {
        out[k] = `<${k}>`;
        continue;
      }
      out[k] = normalize(v, k);
    }
    return out;
  };

  return normalize(doc);
};

const acceptEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.acceptSuggestion(suggestionId);
  }
  reviewer.acceptAll();
};

const rejectEverything = (reviewer: FolioDocxReviewer): void => {
  for (const { suggestionId } of reviewer.exportPendingSuggestions()) {
    reviewer.rejectSuggestion(suggestionId);
  }
  reviewer.rejectAll();
};

const resolveRevisions = (
  reviewer: FolioDocxReviewer,
  revisionIds: readonly number[],
  resolution: "accept" | "reject",
): void => {
  const ordered =
    resolution === "reject" ? [...revisionIds].toReversed() : revisionIds;
  for (const id of ordered) {
    if (resolution === "accept") {
      reviewer.acceptChange(id);
    } else {
      reviewer.rejectChange(id);
    }
  }
};

/**
 * Run `operations` as a batch and as restated single calls in listed order
 * (via `replayInListedOrder` from `./contract-replay`), asserting full
 * contract agreement across live, accepted, rejected, and per-operation
 * revision ownership views.
 */
export const expectBatchEqualsReplay = async ({
  bytes,
  operations,
  mode,
  story,
  author = "Reviewer",
  atomic,
}: ExpectBatchEqualsReplayOptions) => {
  const openReviewer = () =>
    FolioDocxReviewer.fromBuffer(toBuffer(bytes), {
      author,
      session: "canonical",
    });

  const batchReviewer = await openReviewer();
  const replayReviewer = await openReviewer();

  const initialDocument = batchReviewer.toDocument();
  const baseline = collectBaselineIds(initialDocument);
  const originalIds = new Set(
    snapshotOf(batchReviewer, story).blocks.map((b) => idKey(b.id)),
  );

  // 1. Run as a single batch (one timestamp for the batch).
  const batchDate = new Date(Date.UTC(2026, 0, 2, 3, 4, 0)).toISOString();
  const batchResult = applyTo(batchReviewer, {
    mode,
    operations,
    ...(atomic === undefined ? {} : { atomic }),
    ...(story === undefined ? {} : { story }),
    revisionStamp: { date: batchDate, idSeed: 100_000 },
  });

  // One undo of the batch gives the document it read back, exactly.
  if (batchResult.undoHandle !== null) {
    const undone = await openReviewer();
    const { undoHandle } = applyTo(undone, {
      mode,
      operations,
      ...(atomic === undefined ? {} : { atomic }),
      ...(story === undefined ? {} : { story }),
      revisionStamp: { date: batchDate, idSeed: 100_000 },
    });
    if (undoHandle === null) panic("An applied batch can be undone.");
    expect(undone.undoDocumentOperations(undoHandle)).toEqual({
      status: "undone",
      undoHandle,
    });
    expect(
      normalizeDocumentForComparison(undone.toDocument(), baseline),
    ).toEqual(normalizeDocumentForComparison(initialDocument, baseline));
  }

  // 2. Run as restated single calls in listed order.
  const isAtomic = atomic === true;
  const { outcomes } = replayInListedOrder({
    target: replayReviewer,
    operations,
    mode,
    ...(story === undefined ? {} : { story }),
    atomic: isAtomic,
    stampForIndex: (index) => ({
      date: batchDate,
      idSeed: 100_000 + 100 * (index + 1),
    }),
    read: () => undefined,
  });

  const replayApplied = outcomes.filter((o) => o.status === "applied");
  const replaySkipped = outcomes.filter((o) => o.status === "skipped");

  // 3. Atomic rejection: every operation is skipped (non-failing ops as
  // `atomicBatchRejected`) and the document is completely untouched.
  if (isAtomic && replaySkipped.length > 0) {
    expect(batchResult.applied).toEqual([]);
    const skippedById = new Map(
      batchResult.skipped.map((s) => [s.id, s.reason]),
    );
    expect(skippedById.size).toBe(operations.length);
    const replayFailedIds = new Map(replaySkipped.map((s) => [s.id, s.reason]));
    for (const op of operations) {
      const reason = skippedById.get(op.id);
      expect(reason).toBeDefined();
      const expectedFail = replayFailedIds.get(op.id);
      if (expectedFail === undefined) {
        expect(reason).toBe("atomicBatchRejected");
      }
    }
    expect(
      normalizeDocumentForComparison(batchReviewer.toDocument(), baseline),
    ).toEqual(normalizeDocumentForComparison(initialDocument, baseline));
    return { batchReviewer, replayReviewer, batchResult };
  }

  // 4. Compare applied & skipped ids + exact skip reasons.
  const batchSummary = [
    ...batchResult.applied.map((a) => ({ id: a.id, status: "applied" })),
    ...batchResult.skipped.map(({ id, reason }) => ({
      id,
      status: "skipped",
      reason,
    })),
  ];
  const replaySummary = [
    ...replayApplied.map((a) => ({ id: a.id, status: "applied" })),
    ...replaySkipped.map(({ id, reason }) => ({
      id,
      status: "skipped",
      reason,
    })),
  ];
  expect(batchSummary).toEqual(replaySummary);

  // 5. Compare paragraphIdentity receipt kinds (normalizing created ids).
  const normIdentity = (id: ParagraphIdentity | undefined) => {
    if (id === undefined) return undefined;
    if (id.type === "retained") {
      return {
        type: id.type,
        blockId: originalIds.has(idKey(id.blockId)) ? idKey(id.blockId) : "new",
      };
    }
    return {
      type: id.type,
      blockId: originalIds.has(idKey(id.blockId)) ? idKey(id.blockId) : "new",
      retiredBlockId: originalIds.has(idKey(id.retiredBlockId))
        ? idKey(id.retiredBlockId)
        : "new",
    };
  };
  expect(
    batchResult.applied.map((a) => ({
      id: a.id,
      identity: normIdentity(a.paragraphIdentity),
    })),
  ).toEqual(
    replayApplied.map((a) => ({
      id: a.id,
      identity: normIdentity(a.paragraphIdentity),
    })),
  );

  // 6. Compare full live `toDocument()` across all stories.
  expect(
    normalizeDocumentForComparison(batchReviewer.toDocument(), baseline),
  ).toEqual(
    normalizeDocumentForComparison(replayReviewer.toDocument(), baseline),
  );

  // 7. Compare accepted, rejected, and per-operation ownership states.
  if (mode !== "direct") {
    const batchAccepted = batchReviewer.fork();
    const replayAccepted = replayReviewer.fork();
    acceptEverything(batchAccepted);
    acceptEverything(replayAccepted);
    expect(
      normalizeDocumentForComparison(batchAccepted.toDocument(), baseline),
    ).toEqual(
      normalizeDocumentForComparison(replayAccepted.toDocument(), baseline),
    );

    const batchRejected = batchReviewer.fork();
    const replayRejected = replayReviewer.fork();
    rejectEverything(batchRejected);
    rejectEverything(replayRejected);
    expect(
      normalizeDocumentForComparison(batchRejected.toDocument(), baseline),
    ).toEqual(
      normalizeDocumentForComparison(replayRejected.toDocument(), baseline),
    );

    // Ownership: accepting or rejecting ONE operation's revisions (or
    // suggestion) leaves the same document on both sides.
    if (mode === "tracked-changes" && batchResult.applied.length >= 2) {
      const limit = Math.min(batchResult.applied.length, 20);
      for (let i = 0; i < limit; i += 1) {
        const bOp = batchResult.applied[i]!;
        const rOp = replayApplied[i]!;
        const bRevIds = bOp.revisionIds ?? [];
        const rRevIds = rOp.revisionIds ?? [];
        if (bRevIds.length === 0 && rRevIds.length === 0) continue;

        const bAccOne = batchReviewer.fork();
        const rAccOne = replayReviewer.fork();
        resolveRevisions(bAccOne, bRevIds, "accept");
        resolveRevisions(rAccOne, rRevIds, "accept");
        expect(
          normalizeDocumentForComparison(bAccOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rAccOne.toDocument(), baseline),
        );

        const bRejOne = batchReviewer.fork();
        const rRejOne = replayReviewer.fork();
        resolveRevisions(bRejOne, bRevIds, "reject");
        resolveRevisions(rRejOne, rRevIds, "reject");
        expect(
          normalizeDocumentForComparison(bRejOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rRejOne.toDocument(), baseline),
        );
      }
    } else if (mode === "suggested" && batchResult.applied.length >= 2) {
      const limit = Math.min(batchResult.applied.length, 20);
      for (let i = 0; i < limit; i += 1) {
        const opId = batchResult.applied[i]!.id;
        const bAccOne = batchReviewer.fork();
        const rAccOne = replayReviewer.fork();
        bAccOne.acceptSuggestion(opId);
        rAccOne.acceptSuggestion(opId);
        expect(
          normalizeDocumentForComparison(bAccOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rAccOne.toDocument(), baseline),
        );

        const bRejOne = batchReviewer.fork();
        const rRejOne = replayReviewer.fork();
        bRejOne.rejectSuggestion(opId);
        rRejOne.rejectSuggestion(opId);
        expect(
          normalizeDocumentForComparison(bRejOne.toDocument(), baseline),
        ).toEqual(
          normalizeDocumentForComparison(rRejOne.toDocument(), baseline),
        );
      }
    }
  }

  return { batchReviewer, replayReviewer, batchResult };
};
