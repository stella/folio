/**
 * A batch on the reference editor: the batch contract's own replay, with the
 * editor's single operation as the call it sends. The editor knows one
 * operation at a time; the order, and where an operation's address stands
 * after the ones before it, are the replay's.
 */
import { panic } from "better-result";
import type { EditorState, Transaction } from "prosemirror-state";

import {
  replayInListedOrder,
  type ReplayTarget,
} from "../../../../../test/consumer-scenarios/support/contract-replay";
import type {
  FolioAIEditApplyOutcome,
  FolioAIEditView,
} from "../../ai-edits/applyTypes";
import { createFolioAIEditSnapshot } from "../../ai-edits/snapshot";
import type {
  FolioAIEditApplyMode,
  FolioAIEditSnapshot,
} from "../../ai-edits/types";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
} from "../../document-operations";
import { JOINED_RUNS_RESTYLED_META } from "../../prosemirror/extensions/features/JoinedRunStyleExtension";

/** The move ids that name exactly one deletion and one insertion. */
export const pairedMoveIds = (
  operations: readonly { type: string; moveId?: string }[],
): ReadonlySet<string> => {
  const halves = new Map<string, { from: number; to: number }>();
  for (const { type, moveId } of operations) {
    if (moveId === undefined) continue;
    const { from, to } = halves.get(moveId) ?? { from: 0, to: 0 };
    halves.set(
      moveId,
      type === "deleteBlock" ? { from: from + 1, to } : { from, to: to + 1 },
    );
  }
  return new Set(
    [...halves].flatMap(([moveId, { from, to }]) =>
      from === 1 && to === 1 ? [moveId] : [],
    ),
  );
};

/** `operation`, its `moveId` left out when it names no whole move. */
const withoutUnpairedMove = (
  operation: FolioDocumentOperation,
  moves: ReadonlySet<string>,
): FolioDocumentOperation => {
  if (
    !("moveId" in operation) ||
    operation.moveId === undefined ||
    moves.has(operation.moveId)
  )
    return operation;
  const { moveId: _moveId, ...plain } = operation;
  return plain;
};

type SingleOperationRequest = {
  view: FolioAIEditView;
  snapshot: FolioAIEditSnapshot;
  operation: FolioDocumentOperation;
  /** The first revision id this operation may allocate. */
  idSeed: number;
  /** The moves whose two halves are written as one relocation. */
  moves: ReadonlySet<string>;
};

type ApplyInListedOrderOptions = {
  view: FolioAIEditView;
  snapshot: FolioAIEditSnapshot;
  operations: readonly FolioDocumentOperation[];
  mode: FolioAIEditApplyMode;
  idSeed: number;
  /** What applies one operation, made anew for each run of the batch. */
  startRun: () => (request: SingleOperationRequest) => FolioAIEditApplyOutcome;
};

type BatchRun = {
  outcome: FolioAIEditApplyOutcome;
  transactions: readonly Transaction[];
};

/** `operations` one at a time, with `moves` as relocations; nothing is dispatched. */
const runInTurn = ({
  view,
  snapshot,
  operations,
  mode,
  idSeed: firstIdSeed,
  startRun,
  moves,
}: ApplyInListedOrderOptions & { moves: ReadonlySet<string> }): BatchRun => {
  const applyOne = startRun();
  let state: EditorState = view.state;
  const transactions: Transaction[] = [];
  const outcomes = new Map<string, FolioAIEditApplyOutcome>();
  let idSeed = firstIdSeed;
  const read = () =>
    transactions.length === 0 ? snapshot : createFolioAIEditSnapshot(state.doc);
  const target: ReplayTarget = {
    getContent: () => read().blocks,
    snapshot: read,
    applyDocumentOperations: (batch, { snapshot: live }) => {
      const operation = batch.operations.at(0);
      if (operation === undefined)
        return panic("A single call lost its operation");
      if ("textFormat" in operation && operation.type === "insertTable")
        return panic("The editor takes a table's rows, not its markdown");
      const before = state.doc;
      const outcome = applyOne({
        view: {
          state,
          dispatch: (transaction) => {
            const next = state.applyTransaction(transaction);
            ({ state } = next);
            transactions.push(...next.transactions);
          },
        },
        snapshot: live,
        operation: withoutUnpairedMove(operation, moves),
        idSeed,
        moves,
      });
      idSeed = outcome.nextRevisionId;
      outcomes.set(operation.id, outcome);
      const known = new Set(live.blocks.map(({ id }) => id));
      const put =
        before === state.doc
          ? []
          : read().blocks.flatMap(({ id }) => (known.has(id) ? [] : [id]));
      return {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        status: "committed",
        applied: outcome.applied.map((applied) => ({
          ...applied,
          ...(put.length > 0 && { blockIds: put }),
        })),
        skipped: outcome.skipped,
        issues: [],
        receipts: [],
        paragraphs: [],
        undoHandle: null,
        nextRevisionId: outcome.nextRevisionId,
      };
    },
  };
  const replay = replayInListedOrder({
    target,
    operations: operations.map((operation) =>
      withoutUnpairedMove(operation, moves),
    ),
    mode,
    read: () => undefined,
  });
  const ran = [...outcomes.values()];
  const normalizations = ran.flatMap((outcome) => outcome.normalizations ?? []);
  const outcome = {
    applied: replay.outcomes.flatMap(
      ({ id }) => outcomes.get(id)?.applied ?? [],
    ),
    skipped: replay.outcomes.flatMap((answer) => {
      if (answer.status === "applied") return [];
      const reason =
        answer.reason === "removedContent" ? "removedContent" : "missingBlock";
      return outcomes.get(answer.id)?.skipped ?? [{ id: answer.id, reason }];
    }),
    ...(normalizations.length > 0 && { normalizations }),
    nextRevisionId: idSeed,
  } satisfies FolioAIEditApplyOutcome;
  return { outcome, transactions };
};

/**
 * `operations` as one transaction, one at a time in listed order. A move with
 * a skipped half is none: the batch runs again with its halves apart.
 */
export const applyInListedOrder = (
  options: ApplyInListedOrderOptions,
): FolioAIEditApplyOutcome => {
  const { view, operations } = options;
  let moves = pairedMoveIds(operations);
  let run = runInTurn({ ...options, moves });
  while (moves.size > 0) {
    const applied = new Set(run.outcome.applied.map(({ id }) => id));
    const broken = new Set(
      operations.flatMap((operation) =>
        "moveId" in operation &&
        operation.moveId !== undefined &&
        !applied.has(operation.id)
          ? [operation.moveId]
          : [],
      ),
    );
    const whole = new Set([...moves].filter((moveId) => !broken.has(moveId)));
    if (whole.size === moves.size) break;
    moves = whole;
    run = runInTurn({ ...options, moves });
  }
  const { outcome, transactions } = run;
  if (transactions.length > 0) {
    const { tr } = view.state;
    for (const transaction of transactions) {
      for (const step of transaction.steps) tr.step(step);
      if (transaction.getMeta(JOINED_RUNS_RESTYLED_META) === true)
        tr.setMeta(JOINED_RUNS_RESTYLED_META, true);
    }
    view.dispatch(tr);
  }
  return outcome;
};
