import { panic, Result } from "better-result";

import type { Document } from "../../model/document";
import { maxOf } from "../../model/extremes";
import { storyParagraphs } from "../blocks";
import { validateOpsDocument } from "../contract";
import { equalForStaleness, structurallyEqual } from "../equality";
import { IDENTITY_SPACES, packageIdentityKeys, slotKey } from "../ids";
import { paragraphLength } from "../offsets";
import { isSameAuthorRecord } from "../revisionOwner";
import { documentStories, findStoryBody } from "../stories";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
} from "../types";
import { captureDocumentOp, restoreDocumentOp } from "../wire";
import { applyClientBatch } from "./applyBatch";
import type {
  ClientChangeBatch,
  ClientDocumentChange,
  ClientNotice,
  createClient,
  EnqueueOptions,
} from "./client";
import { CLIENT_BATCH_KINDS, type ClientBatchOps } from "./clientBatchKinds";
import { applyRebasedBatch } from "./continuedInsertion";
import { dependentChanges, removalConflict } from "./dependentContent";
import {
  BATCH_REJECTION_REASONS,
  BatchRejection,
  type DocumentBatch,
  type SequencedBatch,
  validateDocumentBatch,
  validateSequencedBatch,
} from "./envelope";
import { foldBatches, foldClientBatches } from "./foldBatches";
import type { SequencingKernel } from "./kernel";
import { type MovingBatch, rebaseWithMovedText } from "./movedText";
import { transformPosition } from "./position";
import {
  goneEdits,
  inDocumentOrder,
  joinedRuns,
  type ReturningText,
  sameCharacters,
  strikesOver,
  takesTextAt,
  textOf,
  type TextSpan,
  unstruckIn,
} from "./returningText";
import type { BatchAck, BatchReject } from "./sequencer";
import type {
  BatchAbsorptions,
  BatchSplitLengths,
  TransformOptions,
} from "./transform";

type BatchSource = Pick<SequencedBatch, "opId" | "actor" | "revision">;

const PENDING_STATUSES = {
  QUEUED: "queued",
  SUBMITTED: "submitted",
  ACKNOWLEDGED: "acknowledged",
} as const;

type PendingEntry = {
  batch: DocumentBatch;
  inverse: readonly DocumentOp[];
  effects: NonNullable<SequencedBatch["effects"]>;
  status: (typeof PENDING_STATUSES)[keyof typeof PENDING_STATUSES];
  /** How often its text was typed again; absent unless its author typed it. */
  returns?: number;
  crossings?: Set<string>;
};

/** How often one text is typed again before its refusal stands. */
const RETURN_LIMIT = 3;

/** Text of a batch the document no longer shows. */
type HeldText = Omit<ReturningText, "struck"> & {
  source: ReturningText;
  opId: string;
  returns: number;
};

// Whether two documents hold the same paragraphs, story by story, at the same
// lengths: a position by paragraph id and offset means the same place in both.
const sameOffsets = (left: Document, right: Document): boolean => {
  const shape = (document: Document) =>
    documentStories(document).map((story) => {
      const body = findStoryBody(document, story);
      return body === undefined
        ? []
        : storyParagraphs(body).map(({ paragraph }) => [
            paragraph.paraId,
            paragraphLength(paragraph),
          ]);
    });
  return structurallyEqual(shape(left), shape(right));
};

const decides = ({ ops }: DocumentBatch): boolean =>
  ops.some(({ type }) => type === DOCUMENT_OP_TYPES.RESOLVE_REVISION);

const inserts = ({ ops }: DocumentBatch): boolean =>
  ops.some(({ type }) => type === DOCUMENT_OP_TYPES.INSERT_CONTENT);

const splits = ({ ops }: DocumentBatch): boolean =>
  ops.some(({ type }) => type === DOCUMENT_OP_TYPES.SPLIT_BLOCK);

type Measured = Pick<TransformOptions, "absorbedRevisions" | "splitLengths">;

/** `createClient` over the given kernel. */
export const clientOver = (
  document: Document,
  kernel: SequencingKernel,
): ReturnType<typeof createClient> => {
  const valid = validateOpsDocument(document);
  if (valid.isErr()) {
    throw valid.error;
  }
  let confirmed = document;
  let current = document;
  const deferredParts = new Set<string>();
  let headRev = 0;
  let entries: PendingEntry[] = [];
  let inFlight: string | undefined;
  // The submitted batch that no longer rebases here: the document stops
  // showing it, but the authority answers it, so only its rejection drops it.
  let withheld: PendingEntry | undefined;
  const received = new Map<number, SequencedBatch>();
  const history = new Map<number, SequencedBatch>();
  const appliedIds = new Set<string>();
  const localIds = new Set<string>();
  const notices: ClientNotice[] = [];
  /** In document order, each placed in `current`. */
  const sources = new WeakMap<ClientDocumentChange, readonly ReturningText[]>();
  let held: HeldText[] = [];
  /** What a batch whose text is held struck in its place, in `current`. */
  const struck = new Map<string, readonly TextSpan[]>();
  /** Batches some of whose text has no place in the document any more. */
  const placeless = new Set<string>();
  /**
   * Text a refused deletion left standing, and the edits made knowing it
   * deleted: the same text typed by one of them, as moving or redoing does,
   * is no text the document misses.
   */
  let restorations: { by: string; text: string; known: Set<string> }[] = [];
  /** How many of the held texts `returnText` is having typed. */
  let typing: { texts: number; returns: number } | undefined;

  const drop = (entry: PendingEntry, reason: BatchRejection): void => {
    notices.push({ opId: entry.batch.opId, reason, ops: entry.batch.ops });
  };

  // The replacement itself as positions move over it: each pending batch
  // taken back and each survivor put again on its own, so a position in a
  // survivor's text goes with it.
  const replayMoves = (
    previous: Document,
    previousEntries: readonly PendingEntry[],
    sequenced: readonly DocumentOp[],
    source: BatchSource,
  ): readonly ClientChangeBatch[] | undefined => {
    const steps: (ClientBatchOps & { moved?: string })[] = [
      ...previousEntries.toReversed().map(({ batch, inverse }) => ({
        kind: CLIENT_BATCH_KINDS.INVERSE,
        ops: inverse,
        moved: batch.opId,
      })),
      ...(sequenced.length === 0
        ? []
        : [{ kind: CLIENT_BATCH_KINDS.EDIT, ops: sequenced }]),
      ...entries.map(({ batch }) => ({
        kind: CLIENT_BATCH_KINDS.EDIT,
        ops: batch.ops,
        moved: batch.opId,
      })),
    ];
    const folded = foldClientBatches(previous, steps, kernel.applyBatch);
    if (folded.isErr()) return undefined;
    const { effects } = folded.value;
    const envelope: Omit<SequencedBatch, "ops"> = {
      schema: DOCUMENT_OP_SCHEMA_VERSION,
      opId: source.opId,
      actor: source.actor,
      revision: source.revision,
      baseRev: source.revision - 1,
    };
    return steps.map((step, index) =>
      Object.assign(
        {
          effects:
            effects[index] ?? panic("A folded batch reports its effects."),
        },
        envelope,
        step,
      ),
    );
  };

  // Every pending batch undone, the sequenced ops applied, the survivors
  // replayed. A rejection sequences nothing: no batch stands for it.
  const replacement = (
    previous: Document,
    previousEntries: readonly PendingEntry[],
    sequenced: readonly DocumentOp[],
    source: BatchSource,
    rebased?: readonly ClientChangeBatch[],
  ): ClientDocumentChange => {
    const moves =
      rebased ?? replayMoves(previous, previousEntries, sequenced, source);
    // Inverses of consecutive batches, reversed, are one batch (L4's run
    // law); every other boundary stays.
    const undone = [...previousEntries]
      .reverse()
      .flatMap(({ inverse }) => inverse);
    const opsLists: ClientBatchOps[] = [
      ...(undone.length === 0
        ? []
        : [{ kind: CLIENT_BATCH_KINDS.INVERSE, ops: undone }]),
      ...(sequenced.length === 0
        ? []
        : [{ kind: CLIENT_BATCH_KINDS.EDIT, ops: sequenced }]),
      ...entries.map(({ batch }) => ({
        kind: CLIENT_BATCH_KINDS.EDIT,
        ops: batch.ops,
      })),
    ];
    const applied = foldClientBatches(previous, opsLists, kernel.applyBatch);
    if (applied.isErr())
      return panic(
        "Pending inverses, sequenced ops and survivors must replay in order.",
      );
    const { effects } = applied.value;
    return {
      type: "replaced",
      batches: opsLists.map(({ kind, ops }, index) => ({
        kind,
        schema: DOCUMENT_OP_SCHEMA_VERSION,
        opId: source.opId,
        actor: source.actor,
        revision: source.revision,
        baseRev: source.revision - 1,
        ops,
        effects: effects[index] ?? panic("A folded batch reports its effects."),
      })),
      ...(moves === undefined ? {} : { moves }),
    };
  };

  // A rebased change is trusted only when its batches, folded in turn, land
  // where the replay did: a transform that does not commute for some pair
  // then costs the history, never a document that differs from the
  // authority's. Where it lands short of the replay, positions still follow
  // it when the two documents hold the same paragraphs at the same lengths.
  const landing = (
    previous: Document,
    change: readonly ClientChangeBatch[],
  ): "exact" | "offsets" | "elsewhere" => {
    const applied = foldClientBatches(previous, change, kernel.applyBatch);
    if (applied.isErr()) return "elsewhere";
    if (equalForStaleness(applied.value.document, current)) return "exact";
    return sameOffsets(applied.value.document, current)
      ? "offsets"
      : "elsewhere";
  };

  // What each batch of `over` joined and the lengths its splits found,
  // applied in turn from `start`: only a decision rebased over a decision and
  // an insertion rebased over a split ask.
  const measuredIn = (
    batch: DocumentBatch,
    over: readonly ClientChangeBatch[],
    start: Document,
  ): Measured => {
    if (
      !(decides(batch) && over.some(decides)) &&
      !(inserts(batch) && over.some(splits))
    )
      return {};
    const absorbedRevisions: BatchAbsorptions[] = [];
    const splitLengths: BatchSplitLengths[] = [];
    let reached = start;
    for (const lead of over) {
      const applied = applyClientBatch(reached, lead, kernel.applyBatch);
      if (applied.isErr()) break;
      absorbedRevisions.push(applied.value.absorbedRevisions);
      splitLengths.push(applied.value.splitLengths);
      reached = applied.value.document;
    }
    return { absorbedRevisions, splitLengths };
  };

  // Batches applied in turn, or undefined when one does not apply.
  const documentAfter = (
    start: Document,
    batches: readonly ClientChangeBatch[],
  ): Document | undefined => {
    const folded = foldClientBatches(start, batches, kernel.applyBatch);
    return folded.isOk() ? folded.value.document : undefined;
  };

  /**
   * One pending batch rebased over `leading`, the batches leading from the
   * document it was made in (`at`) to the one it now applies to, and
   * `leading` carried past it. When `leading` does not carry past it, the
   * later batches move over its inverse, `leading` and its rebased self.
   */
  const passOver = (
    entry: PendingEntry,
    leading: readonly ClientChangeBatch[],
    at: Document,
    fresh: Document,
  ): Result<
    { batch: DocumentBatch; leading: ClientChangeBatch[]; fresh: Document },
    BatchRejection
  > => {
    const mine: SequencedBatch = {
      ...entry.batch,
      revision: headRev + 1,
      effects: entry.effects,
    };
    const options: TransformOptions = {
      localEffects: entry.effects,
      ...measuredIn(entry.batch, leading, at),
    };
    const rebased = rebaseWithMovedText(entry.batch, leading, (batch, over) =>
      kernel.transformBatch(batch, over, options),
    );
    if (rebased.isErr()) return Result.err(rebased.error);
    // A rebased batch that does not apply where it rebased is dropped like
    // one that does not rebase.
    const settled = applyRebasedBatch(
      fresh,
      rebased.value.batch.ops,
      kernel.applyBatch,
    );
    if (settled.isErr())
      return Result.err(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
          message: settled.error.message,
        }),
      );
    const moved: DocumentBatch = {
      ...rebased.value.batch,
      ops: settled.value.ops,
    };
    const redone = settled.value.applied;
    if (entry.status === PENDING_STATUSES.QUEUED && entry.crossings) {
      const conflict = removalConflict(
        dependentChanges(fresh, redone.document, moved.ops, redone.retired)
          .removed,
        [...entry.crossings],
      );
      if (conflict) return Result.err(conflict);
    }
    const carried: ClientChangeBatch[] = [];
    let cursor = at;
    let carriedMine: SequencedBatch = mine;
    // Text that went with moved text, or was put elsewhere than its edit
    // says, moves as a whole: later edits of it follow it there.
    const passable =
      rebased.value.followed || settled.value.displaced ? [] : leading;
    for (const lead of passable) {
      const past = kernel.transformBatch(lead, [carriedMine], {
        order: "before",
        localEffects: lead.effects,
        ...measuredIn(
          lead,
          [{ ...carriedMine, kind: CLIENT_BATCH_KINDS.EDIT }],
          cursor,
        ),
      });
      const next = kernel.transformBatch(carriedMine, [lead], {
        localEffects: carriedMine.effects,
        ...measuredIn(carriedMine, [lead], cursor),
      });
      const afterMine = applyClientBatch(
        cursor,
        {
          kind: CLIENT_BATCH_KINDS.EDIT,
          ops: carriedMine.ops,
        },
        kernel.applyBatch,
      );
      const afterLead = applyClientBatch(cursor, lead, kernel.applyBatch);
      if (
        past.isErr() ||
        next.isErr() ||
        afterMine.isErr() ||
        afterLead.isErr()
      )
        break;
      const pastApplied = applyRebasedBatch(
        afterMine.value.document,
        past.value.ops,
        (shown, ops) =>
          applyClientBatch(shown, { kind: lead.kind, ops }, kernel.applyBatch),
      );
      const nextApplied = applyRebasedBatch(
        afterLead.value.document,
        next.value.ops,
        kernel.applyBatch,
      );
      if (pastApplied.isErr() || nextApplied.isErr()) break;
      carried.push({
        ...past.value,
        ops: pastApplied.value.ops,
        kind: lead.kind,
        revision: lead.revision,
        effects: pastApplied.value.applied.effects,
      });
      carriedMine = {
        ...next.value,
        ops: nextApplied.value.ops,
        revision: headRev + 1,
        effects: nextApplied.value.applied.effects,
      };
      cursor = afterLead.value.document;
    }
    if (carried.length === leading.length)
      return Result.ok({
        batch: moved,
        leading: carried,
        fresh: redone.document,
      });
    // Later batches lose this one, cross `leading`, and take it back as
    // rebased: one that depends on it cannot lose it and is dropped.
    const made = kernel.applyBatch(at, entry.batch.ops);
    if (made.isErr())
      return panic(
        "Pending batch must replay in its original coordinate space.",
      );
    const undone = applyClientBatch(
      made.value.document,
      {
        kind: CLIENT_BATCH_KINDS.INVERSE,
        ops: entry.inverse,
      },
      kernel.applyBatch,
    );
    if (undone.isErr())
      return panic("Recorded inverse must apply after its batch.");
    return Result.ok({
      batch: moved,
      fresh: redone.document,
      leading: [
        {
          ...entry.batch,
          kind: CLIENT_BATCH_KINDS.INVERSE,
          moved: entry.batch.opId,
          ops: entry.inverse,
          revision: headRev + 1,
          effects: undone.value.effects,
        },
        ...leading,
        {
          ...moved,
          kind: CLIENT_BATCH_KINDS.EDIT,
          moved: entry.batch.opId,
          revision: headRev + 1,
          effects: redone.effects,
        },
      ],
    });
  };

  /**
   * Rebase pending batches, made one after another from `original`, over
   * `leading`. A batch that does not rebase is dropped (`forced` drops the
   * first one whatever it is, as a rejection does), and the batches after
   * it rebase as if it had never been made: over its inverse first. Only a
   * batch that depends on it, editing what it put there or deciding a
   * revision it introduced, is dropped too. Returns the kept batches and
   * `leading` carried past them.
   */
  const rebaseRun = ({
    run,
    original,
    leading,
    forced,
  }: {
    run: readonly PendingEntry[];
    original: Document;
    leading: readonly ClientChangeBatch[];
    forced?: BatchRejection;
  }): { kept: PendingEntry[]; leading: ClientChangeBatch[] } => {
    const kept: PendingEntry[] = [];
    const droppedIdentities = new Set<string>();
    let cursor = original;
    let carried = [...leading];
    let fresh =
      documentAfter(original, leading) ??
      panic("The batches leading a pending run must apply in turn.");
    for (const [index, entry] of run.entries()) {
      const made = kernel.applyBatch(cursor, entry.batch.ops);
      if (made.isErr())
        return panic(
          "Pending batch must replay in its original coordinate space.",
        );
      let refusal = index === 0 ? forced : undefined;
      if (
        refusal === undefined &&
        entry.batch.ops.some(
          (op) =>
            op.type === DOCUMENT_OP_TYPES.RESOLVE_REVISION &&
            op.revisionIds.some((id) =>
              droppedIdentities.has(
                slotKey({ space: IDENTITY_SPACES.REVISION, id }),
              ),
            ),
        )
      )
        refusal = new BatchRejection({
          reason: BATCH_REJECTION_REASONS.CONFLICT,
          message:
            "The decision names a revision created by a dropped pending batch.",
        });
      const passed =
        refusal === undefined
          ? passOver(entry, carried, cursor, fresh)
          : Result.err(refusal);
      if (passed.isOk()) {
        kept.push({ ...entry, batch: passed.value.batch });
        carried = passed.value.leading;
        fresh = passed.value.fresh;
      } else {
        // The authority may still sequence a submitted batch that does not
        // rebase here, when its own transform reaches a document it applies
        // to: it is withheld, not dropped, until the authority answers it.
        if (forced === undefined && entry.batch.opId === inFlight)
          withheld = entry;
        else drop(entry, passed.error);
        // Only identities this batch actually introduced are dependencies;
        // unused allocation pools and preexisting revisions are not targets
        // lost with it. Later dropped batches can introduce dependencies too.
        const before = new Set(packageIdentityKeys(cursor.package));
        for (const key of packageIdentityKeys(made.value.document.package))
          if (!before.has(key)) droppedIdentities.add(key);
        const undone = applyClientBatch(
          made.value.document,
          {
            kind: CLIENT_BATCH_KINDS.INVERSE,
            ops: entry.inverse,
          },
          kernel.applyBatch,
        );
        if (undone.isErr())
          return panic("Recorded inverse must apply after its batch.");
        carried = [
          {
            ...entry.batch,
            kind: CLIENT_BATCH_KINDS.INVERSE,
            ops: entry.inverse,
            revision: headRev + 1,
            effects: undone.value.effects,
          },
          ...carried,
        ];
      }
      cursor = made.value.document;
    }
    return { kept, leading: carried };
  };

  /**
   * What the authority's version of an own batch changes for the document
   * showing the client's, as the batches leading from one to the other:
   * undefined where the two versions agree. The authority fits a batch to the
   * document it is sequenced in, the client to each one on the way there.
   */
  const settledElsewhere = (
    local: PendingEntry,
    next: SequencedBatch,
    sequenced: Document,
  ): { shown: Document; leading: ClientChangeBatch[] } | undefined => {
    if (equalForStaleness(local.batch.ops, next.ops)) return undefined;
    const shown = kernel.applyBatch(confirmed, local.batch.ops);
    if (shown.isErr() || equalForStaleness(shown.value.document, sequenced))
      return undefined;
    const undone = applyClientBatch(
      shown.value.document,
      { kind: CLIENT_BATCH_KINDS.INVERSE, ops: shown.value.inverse },
      kernel.applyBatch,
    );
    if (undone.isErr())
      return panic("Recorded inverse must apply after its batch.");
    return {
      shown: shown.value.document,
      leading: [
        {
          ...next,
          kind: CLIENT_BATCH_KINDS.INVERSE,
          moved: next.opId,
          ops: shown.value.inverse,
          effects: undone.value.effects,
        },
        { ...next, kind: CLIENT_BATCH_KINDS.EDIT, moved: next.opId },
      ],
    };
  };

  // The batches a rebase leaves, each under the identity of `source`.
  const underSource = (
    batches: readonly ClientChangeBatch[],
    source: BatchSource,
  ): ClientChangeBatch[] =>
    batches.map((batch) => ({
      ...batch,
      opId: source.opId,
      actor: source.actor,
      revision: source.revision,
    }));

  const replay = (): void => {
    current = confirmed;
    const surviving: PendingEntry[] = [];
    for (const [index, entry] of entries.entries()) {
      const applied = kernel.applyBatch(current, entry.batch.ops);
      if (applied.isErr()) {
        drop(
          entry,
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
            message: applied.error.message,
          }),
        );
        for (const rest of entries.slice(index + 1)) {
          drop(
            rest,
            new BatchRejection({
              reason: BATCH_REJECTION_REASONS.CONFLICT,
              message:
                "An earlier optimistic dependency could not be replayed.",
            }),
          );
        }
        break;
      }
      current = applied.value.document;
      surviving.push({
        ...entry,
        inverse: applied.value.inverse,
        effects: applied.value.effects,
      });
    }
    entries = surviving;
    if (deferredParts.size) {
      const pending = new Set(dependentChanges(confirmed, current).changed);
      for (const key of deferredParts)
        if (!pending.has(key)) deferredParts.delete(key);
    }
  };

  const heldOver = (
    texts: readonly HeldText[],
    over: readonly MovingBatch[],
    affinity: (index: number) => "before" | "after" = () => "before",
  ): HeldText[] =>
    texts.flatMap((text, index) => {
      const at = transformPosition(text.at, over, affinity(index));
      if (at !== undefined) return [Object.assign({}, text, { at })];
      placeless.add(text.opId);
      return [];
    });

  const strikesHeldOver = (
    over: readonly MovingBatch[],
    documents: { before: Document; after: Document },
  ): void => {
    const holding = new Set(held.map(({ opId }) => opId));
    for (const [opId, spans] of struck)
      if (holding.has(opId))
        struck.set(opId, strikesOver(spans, over, documents));
      else struck.delete(opId);
  };

  /**
   * Carry the held text over a change of the document, and hold what stood of
   * the typed batches the change took away.
   */
  const holdOver = (
    previous: Document,
    previousEntries: readonly PendingEntry[],
    change: ClientDocumentChange | undefined,
    sequenced?: string,
  ): void => {
    if (change === undefined) return;
    const standing = new Set(entries.map(({ batch }) => batch.opId));
    const isGone = ({ batch: { opId } }: PendingEntry): boolean =>
      !standing.has(opId) && !appliedIds.has(opId);
    const first = previousEntries.findIndex(isGone);
    const run = first < 0 ? [] : previousEntries.slice(first);
    let before = previous;
    for (const { inverse } of run.toReversed())
      before = applyClientBatch(
        before,
        { kind: CLIENT_BATCH_KINDS.INVERSE, ops: inverse },
        kernel.applyBatch,
      ).unwrap("Recorded inverse must apply after its batch.").document;
    const over =
      change.type === "replaced"
        ? (change.moves ?? change.batches)
        : change.batches;
    const documents = { before: previous, after: current };
    strikesHeldOver(over, documents);
    const taken: HeldText[] = [];
    for (const { opId, typed, deleted, struck: strikes } of goneEdits({
      before,
      run: run.map((entry) => ({
        batch: entry.batch,
        effects: entry.effects,
        gone: isGone(entry),
        typed: entry.returns !== undefined && entry.returns < RETURN_LIMIT,
      })),
      applyBatch: kernel.applyBatch,
    })) {
      const index = run.findIndex(({ batch }) => batch.opId === opId);
      if (deleted !== "")
        restorations.push({
          by: opId,
          text: deleted,
          known: new Set(run.slice(index).map(({ batch }) => batch.opId)),
        });
      const returns = run[index]?.returns ?? 0;
      for (const text of typed)
        taken.push({ ...text, source: text, opId, returns });
      // Its own strike goes with it: not struck any more is no decision.
      if (typed.length > 0)
        struck.set(
          opId,
          strikesOver(strikes, over, { ...documents, struck: "taken back" }),
        );
    }
    if (taken.length > 0) {
      sources.set(
        change,
        taken.map(({ source }) => source),
      );
      held = inDocumentOrder(previous, [...held, ...taken]);
    }
    const own = held.findLastIndex(({ opId }) => opId === sequenced);
    held = heldOver(
      held,
      over,
      // Text the room took after all keeps its place among what is held.
      (index) => (own >= 0 && index > own ? "after" : "before"),
    );
    held = held.filter(({ opId }) => opId !== sequenced);
  };

  const returnText = (
    type: (text: ReturningText, pieces: readonly ReturningText[]) => boolean,
  ): void => {
    // Nothing is sent before the answer, and text of a batch the room took
    // after all is not typed again.
    if (withheld !== undefined) return;
    const refused = new Set(notices.map(({ opId }) => opId));
    held = held.filter(({ opId }) => {
      const text = held
        .flatMap((other) => (other.opId === opId ? textOf(other.runs) : []))
        .join("");
      return restorations.every(
        (restored) =>
          !refused.has(restored.by) ||
          !restored.known.has(opId) ||
          !sameCharacters(restored.text, text),
      );
    });
    const pending = new Set(entries.map(({ batch }) => batch.opId));
    restorations = restorations.filter(({ known }) =>
      [...known].some((opId) => pending.has(opId)),
    );
    const missing = new Set<string>();
    const offered = new Set<string>();
    for (;;) {
      const [first] = held;
      if (first === undefined) break;
      // Texts standing together are typed as one.
      const others = held.findIndex(
        (text) =>
          !isSameAuthorRecord(text, first) ||
          !equalForStaleness(text.at, first.at),
      );
      const texts = held.slice(0, others < 0 ? held.length : others);
      const { at, author } = first;
      const returns = maxOf(texts.map((text) => text.returns)) + 1;
      typing = { texts: texts.length, returns };
      // The last time, the text goes back alone.
      const strikes =
        returns < RETURN_LIMIT && author !== undefined
          ? unstruckIn(
              current,
              [...new Set(texts.map(({ opId }) => opId))].flatMap(
                (opId) => struck.get(opId) ?? [],
              ),
            )
          : [];
      for (const { opId } of texts) struck.delete(opId);
      const typed =
        takesTextAt(current, at) &&
        type(
          {
            at,
            runs: joinedRuns(texts.flatMap(({ runs }) => runs)),
            ...(author === undefined ? {} : { author }),
            ...(strikes.length === 0 ? {} : { struck: strikes }),
          },
          texts.map(({ source }) => source),
        );
      typing = undefined;
      held = held.slice(texts.length);
      for (const { opId } of texts) {
        offered.add(opId);
        if (!typed || placeless.has(opId)) missing.add(opId);
      }
    }
    for (const [index, notice] of notices.entries())
      if (offered.has(notice.opId) && !missing.has(notice.opId))
        notices[index] = { ...notice, textReturned: true };
  };

  const enqueue = (
    batch: DocumentBatch,
    { typed = false }: EnqueueOptions = {},
  ): Result<DocumentBatch, BatchRejection> => {
    const validated = validateDocumentBatch(batch);
    if (validated.isErr()) {
      return validated;
    }
    batch = validated.value;
    if (
      batch.revision !== undefined ||
      batch.baseRev !== headRev ||
      localIds.has(batch.opId)
    ) {
      return Result.err(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.INVALID_BATCH,
          message:
            "Local batch must name the current revision and a fresh operation id.",
        }),
      );
    }
    const applied = kernel.applyBatch(current, batch.ops);
    if (applied.isErr()) {
      return Result.err(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
          message: applied.error.message,
        }),
      );
    }
    const normalizedOps: DocumentOp[] = [];
    for (const [index, op] of validated.value.ops.entries()) {
      const restored = restoreDocumentOp(op);
      if (restored.isErr()) {
        return Result.err(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
            message: restored.error.message,
          }),
        );
      }
      const admitted = restored.value;
      const effect = applied.value.effects.at(index);
      normalizedOps.push(
        captureDocumentOp(
          admitted.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK &&
            effect?.type === DOCUMENT_OP_TYPES.SPLIT_BLOCK
            ? { ...admitted, newHalf: effect.newHalf }
            : admitted,
        ),
      );
    }
    const normalized = { ...validated.value, ops: normalizedOps };
    entries.push({
      ...(deferredParts.size ? { crossings: new Set(deferredParts) } : {}),
      batch: normalized,
      inverse: applied.value.inverse,
      effects: applied.value.effects,
      status: PENDING_STATUSES.QUEUED,
      ...(typed ? { returns: typing?.returns ?? 0 } : {}),
    });
    const made = [
      { ...normalized, revision: headRev + 1, effects: applied.value.effects },
    ];
    strikesHeldOver(made, { before: current, after: applied.value.document });
    // Held text stays before what is typed at its place now, unless that is
    // held text standing before it.
    held = heldOver(held, made, () =>
      typing === undefined ? "before" : "after",
    );
    localIds.add(batch.opId);
    current = applied.value.document;
    return Result.ok(normalized);
  };

  const nextSubmission = (): DocumentBatch | undefined => {
    if (inFlight !== undefined) {
      return undefined;
    }
    const first = entries.at(0);
    if (first === undefined) {
      return undefined;
    }
    const batch = { ...first.batch, baseRev: headRev };
    entries[0] = { ...first, batch, status: PENDING_STATUSES.SUBMITTED };
    inFlight = batch.opId;
    return batch;
  };

  const receiveAck = (ack: BatchAck): void => {
    entries = entries.map((entry) =>
      entry.batch.opId === ack.opId
        ? { ...entry, status: PENDING_STATUSES.ACKNOWLEDGED }
        : entry,
    );
    if (appliedIds.has(ack.opId) && inFlight === ack.opId) {
      inFlight = undefined;
    }
  };

  const receiveReject = (
    rejection: BatchReject,
  ): readonly ClientDocumentChange[] => {
    const index = entries.findIndex(
      ({ batch }) => batch.opId === rejection.opId,
    );
    if (index < 0) {
      if (inFlight === rejection.opId) {
        inFlight = undefined;
      }
      // The document already stopped showing a withheld batch.
      if (withheld?.batch.opId === rejection.opId) {
        drop(withheld, rejection.reason);
        withheld = undefined;
        if (rejection.reason.reason === BATCH_REJECTION_REASONS.NOT_ADMITTED)
          held = [];
      }
      return [];
    }
    const entry = entries[index];
    if (entry === undefined) {
      return [];
    }
    const previous = current;
    const previousEntries = entries.slice();
    const noticesBefore = notices.length;
    const prefix = entries.slice(0, index);
    const original = foldBatches(
      confirmed,
      prefix.map(({ batch }) => batch),
      kernel.applyBatch,
    );
    if (original.isErr())
      return panic("Pending prefix must replay before a rejection is removed.");
    // Later batches were authored with the rejected edit present: they
    // rebase over its inverse, and only one that depends on it goes too.
    const rebased = rebaseRun({
      run: entries.slice(index),
      original: original.value.document,
      leading: [],
      forced: rejection.reason,
    });
    const source = {
      opId: entry.batch.opId,
      actor: entry.batch.actor,
      revision: headRev + 1,
    };
    const inverse = underSource(rebased.leading, source);
    const retained = [...prefix, ...rebased.kept];
    entries = retained;
    if (inFlight === rejection.opId) {
      inFlight = undefined;
    }
    replay();
    const change = ((): ClientDocumentChange => {
      if (notices.length > noticesBefore + 1)
        return replacement(previous, previousEntries, [], source);
      const landed = landing(previous, inverse);
      switch (landed) {
        case "exact":
          return { type: "rebased", batches: inverse };
        case "offsets":
          return replacement(previous, previousEntries, [], source, inverse);
        case "elsewhere":
          return replacement(previous, previousEntries, [], source);
        default: {
          const exhaustive: never = landed;
          return exhaustive;
        }
      }
    })();
    holdOver(previous, previousEntries, change);
    // Its sender may no longer edit.
    if (rejection.reason.reason === BATCH_REJECTION_REASONS.NOT_ADMITTED)
      held = [];
    return [change];
  };

  const receiveBroadcast = (
    batch: SequencedBatch,
  ): Result<readonly ClientDocumentChange[], BatchRejection> => {
    const checked = validateSequencedBatch(batch);
    if (checked.isErr()) return Result.err(checked.error);
    batch = checked.value;
    if (
      !Number.isSafeInteger(batch.revision) ||
      batch.revision < 1 ||
      batch.baseRev !== batch.revision - 1
    ) {
      return Result.err(
        new BatchRejection({
          reason: BATCH_REJECTION_REASONS.INVALID_BATCH,
          message: "Broadcast does not name an adjacent journal revision.",
        }),
      );
    }
    const existing =
      history.get(batch.revision) ?? received.get(batch.revision);
    if (existing !== undefined) {
      return equalForStaleness(existing, batch)
        ? Result.ok([])
        : Result.err(
            new BatchRejection({
              reason: BATCH_REJECTION_REASONS.CONFLICT,
              message:
                "Broadcast conflicts with a previously delivered revision.",
            }),
          );
    }
    received.set(batch.revision, batch);
    const changes: ClientDocumentChange[] = [];
    while (received.has(headRev + 1)) {
      const next = received.get(headRev + 1);
      if (next === undefined) {
        break;
      }
      if (appliedIds.has(next.opId)) {
        return Result.err(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.CONFLICT,
            message: "An operation id appears at two journal revisions.",
          }),
        );
      }
      const applied = kernel.applyBatch(confirmed, next.ops);
      if (applied.isErr()) {
        return Result.err(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.INVALID_OPERATION,
            message: applied.error.message,
          }),
        );
      }
      const local = entries.find(
        ({ batch: pendingBatch }) => pendingBatch.opId === next.opId,
      );
      if (local !== undefined && local.batch.actor !== next.actor) {
        return Result.err(
          new BatchRejection({
            reason: BATCH_REJECTION_REASONS.CONFLICT,
            message:
              "A broadcast reuses a pending operation id under another actor.",
          }),
        );
      }
      // Measure on confirmed documents: an earlier pending removal may
      // temporarily hide this part, then expose it when refused.
      let changed: string[] | undefined;
      for (const entry of entries) {
        if (entry.batch.actor === next.actor) continue;
        changed ??= dependentChanges(confirmed, applied.value.document).changed;
        entry.crossings ??= new Set();
        for (const key of changed) entry.crossings.add(key);
      }
      const previous = current;
      const previousEntries = entries.slice();
      const noticesBefore = notices.length;
      let rebasedRemote: ClientChangeBatch[] | undefined;
      if (inFlight === next.opId) {
        inFlight = undefined;
      }
      if (withheld?.batch.opId === next.opId) {
        withheld = undefined;
      }
      // An own batch still pending is already shown, unless the authority
      // settled it elsewhere; a withheld one comes back as a foreign batch
      // does.
      if (local !== undefined) {
        const later = entries.filter(
          ({ batch: pendingBatch }) => pendingBatch.opId !== next.opId,
        );
        const elsewhere = settledElsewhere(local, next, applied.value.document);
        if (elsewhere === undefined) entries = later;
        else {
          const rebased = rebaseRun({
            run: later,
            original: elsewhere.shown,
            leading: elsewhere.leading,
          });
          entries = rebased.kept;
          rebasedRemote = underSource(rebased.leading, next);
        }
      } else {
        const rebased = rebaseRun({
          run: entries,
          original: confirmed,
          leading: [{ ...next, kind: CLIENT_BATCH_KINDS.EDIT }],
        });
        entries = rebased.kept;
        rebasedRemote = underSource(rebased.leading, next);
      }
      confirmed = applied.value.document;
      headRev = next.revision;
      appliedIds.add(next.opId);
      received.delete(headRev);
      history.set(headRev, next);
      replay();
      // Undo can restore the old part without ever showing the new version.
      if (changed?.length && entries.length) {
        const shown = new Set(dependentChanges(previous, current).changed);
        for (const key of changed) if (!shown.has(key)) deferredParts.add(key);
      }
      const changesBefore = changes.length;
      const source = {
        opId: next.opId,
        actor: next.actor,
        revision: next.revision,
      };
      // An own batch coming back moves nothing the client had not shown.
      if (notices.length > noticesBefore)
        changes.push(
          replacement(
            previous,
            previousEntries,
            next.ops,
            source,
            rebasedRemote !== undefined &&
              landing(previous, rebasedRemote) !== "elsewhere"
              ? rebasedRemote
              : undefined,
          ),
        );
      else if (rebasedRemote !== undefined) {
        const landed =
          previousEntries.length > 0
            ? landing(previous, rebasedRemote)
            : "exact";
        switch (landed) {
          case "exact":
            changes.push({ type: "rebased", batches: rebasedRemote });
            break;
          case "offsets":
            changes.push(
              replacement(
                previous,
                previousEntries,
                next.ops,
                source,
                rebasedRemote,
              ),
            );
            break;
          case "elsewhere":
            changes.push(
              replacement(previous, previousEntries, next.ops, source),
            );
            break;
          default: {
            const exhaustive: never = landed;
            return exhaustive;
          }
        }
      }
      holdOver(previous, previousEntries, changes[changesBefore], next.opId);
    }
    return Result.ok(changes);
  };

  return {
    enqueue,
    nextSubmission,
    receiveAck,
    receiveReject,
    receiveBroadcast,
    takenText: (change) => sources.get(change) ?? [],
    returnText,
    get document(): Document {
      return current;
    },
    get headRev(): number {
      return headRev;
    },
    get pending(): readonly DocumentBatch[] {
      return entries
        .filter(({ status }) => status !== PENDING_STATUSES.ACKNOWLEDGED)
        .map(({ batch }) => batch);
    },
    get waitingTexts(): number {
      return new Set(held.map(({ opId }) => opId)).size;
    },
    get notices(): readonly ClientNotice[] {
      const waiting = new Set(held.map(({ opId }) => opId));
      const unsettled = notices.findIndex(({ opId }) => waiting.has(opId));
      return unsettled < 0 ? notices.slice() : notices.slice(0, unsettled);
    },
  };
};
