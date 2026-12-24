/**
 * The seeded random flows the fuzz scenarios run: chains of public
 * operations (tool calls, core batches, model mistakes, comments,
 * accept/reject, save and reopen) over the synthetic documents, checking
 * after every step that the document saves, reopens to what the reviewer
 * showed, and reads alike everywhere (`STEP_CHECKS`), and that every applied
 * operation did what it asked (support/oracle.ts). A flow is fully
 * determined by its seed, step count, kind and generation: a `"collisions"`
 * flow draws half its batches from `COLLISIONS`.
 *
 * The `"targeted"` generation (the default) aims most operations at edges
 * (support/targets.ts): recently touched blocks, story edges, section
 * breaks, table edges, pending revisions, comment anchors, inline objects,
 * fields and list boundaries, at run, note-reference and surrogate
 * boundaries. It also edits headers, footers and notes, and changes session
 * mid-flow: a save reopened by a new reviewer, and a selective save the same
 * reviewer keeps working after. The `"legacy"` generation draws exactly what
 * flows drew before targeting, so seeds pinned then replay unchanged.
 *
 * Every run also records itself as a flow file (support/flow-file.ts):
 * `runFlowFile` replays one, which is what shrinking, the corpus and the
 * checked-in flows run.
 */

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";

import {
  createReviewerBridge,
  executeFolioToolCallUntyped,
} from "@stll/folio-agents";
import {
  FOLIO_DOCUMENT_OPERATION_TYPES,
  FOLIO_GUARDED_BLOCK_OPERATION_TYPES,
  type FolioDocumentOperationResult,
  type FolioDocumentStoryHandle,
} from "@stll/folio-core/server";

import { assertBatchRequested } from "./batch-outcome.ts";
import {
  observeHits,
  registerFeatureOperations,
  type StepKind,
} from "./coverage.ts";
import {
  COLLISION_FIXTURES,
  FIXTURES,
  IMPORTED_MOVE_FIXTURE,
  importedMoveDocument,
  LINE_BREAK_FIXTURE,
  lineBreakDocument,
  openReviewer,
  pinFixtureParaIds,
  pinnedParaIdsOf,
  scenarioEngine,
  STORY_FIXTURES,
} from "./documents.ts";
import { normalizeAssertion } from "./failure-fingerprints.ts";
import {
  type FeatureCoverage,
  featureCoverageWeight,
  featureOperationHits,
  generatedSelection,
  parseFeatureCoverage,
} from "./feature-coverage.ts";
import { renderFixtureSpec } from "./fixture-render.ts";
import {
  drawFixtureSpec,
  type FixtureSpec,
  fixtureSpecDigest,
  GRAMMAR_FIXTURE,
} from "./fixture-spec.ts";
import {
  type Action,
  actionsOf,
  type ExpectedRefusal,
  type FlowFile,
  type FlowKind,
  type FlowStep,
  type Generation,
} from "./flow-file.ts";
import {
  assertReadersAgree,
  assertReopenedShows,
  assertStoryInventory,
  holdsPendingSuggestions,
  saveAndReopen,
  visibleState,
} from "./invariants.ts";
import { LARGE_DOCUMENT_FIXTURE, largeDocument } from "./large-document.ts";
import { startRelations } from "./metamorphic.ts";
import {
  type AppliedOperation,
  type Block,
  COLLISIONS,
  coreBatch,
  GENERATORS,
  GRAMMAR_GENERATORS,
  identifyOperation,
  MISTAKES,
  type Mode,
  MODES,
  type Operation,
  randomOperation,
  supports,
} from "./operations.ts";
import { assertResolvedTo, capture, captureResolution } from "./oracle.ts";
import {
  createParagraphIdentityRemapping,
  mapParagraphBlockIds,
} from "./paragraph-identity.ts";
import {
  isPublicCorpusFixture,
  loadPublicCorpusFixture,
  type PublicCorpusFixture,
} from "./public-corpus.ts";
import { createRandom, type Random, sentence } from "./random.ts";
import { drawSwarm, swarmIncludesBatch } from "./swarm.ts";
import {
  biasedPicker,
  blocksOfStory,
  featureIndex,
  type Picker,
  storyKindOf,
} from "./targets.ts";
import { setSourcePackage } from "./validity.ts";

type Reviewer = Awaited<ReturnType<typeof openReviewer>>;

export type { FlowKind, Generation } from "./flow-file.ts";

export type Flow = {
  reviewer: Reviewer;
  mode: Mode;
  random: Random;
  /** Ids read earlier that may no longer name a block. */
  seenIds: Set<string>;
  /** What each step did, written before it runs so a throw still names it. */
  log: string[];
  kind: FlowKind;
  generation: Generation;
  /** Blocks earlier steps aimed at, most recent last. */
  recent: string[];
  /** The session the next step runs in. */
  session: StepKind;
  /** The steps so far, as a flow file records them (the running one last). */
  trace: FlowStep[];
  /** The running step, when a flow file planned it. */
  planned: FlowStep | undefined;
  /** Ids of the fixture's blocks that every run of the flow opens with (`stableFixtureIds`). */
  fixtureIds: ReadonlySet<string>;
  paragraphIdentities: ReturnType<typeof createParagraphIdentityRemapping>;
  swarm: string[] | undefined;
  weights: FeatureCoverage | undefined;
  operationHits: Record<string, number> | undefined;
};

const MAIN: FolioDocumentStoryHandle = { type: "main" };

/** The operation generators a flow of `generation` draws from. */
const generatorsOf = (generation: Generation) =>
  generation === "grammar" ? GRAMMAR_GENERATORS : GENERATORS;

/** Read weights only for fresh seeded flows, never while replaying a recorded flow. */
const processFeatureWeights = (): FeatureCoverage | undefined => {
  const weightsPath = process.env["FOLIO_SCENARIO_FEATURE_WEIGHTS"];
  return weightsPath
    ? parseFeatureCoverage(JSON.parse(readFileSync(weightsPath, "utf8")))
    : undefined;
};

const blocksOf = (flow: Flow): readonly Block[] => blocksOfStory(flow.reviewer);

/** The picker a targeted flow aims with, over `story`'s blocks as they are now. */
const pickerFor = (
  flow: Flow,
  story: FolioDocumentStoryHandle = MAIN,
): Picker | ((type: string) => Picker) | undefined => {
  if (flow.generation === "legacy") return undefined;
  const index = featureIndex(flow.reviewer, story);
  const options = { index, recent: flow.recent };
  const coverageWeights = flow.weights;
  if (!coverageWeights) return biasedPicker(flow.random, options);
  return (operation) =>
    biasedPicker(flow.random, {
      ...options,
      coverageWeight: (block) => {
        return featureCoverageWeight({
          operation,
          target: block,
          known: index.features.get(block.id) ?? new Set(),
          story: storyKindOf(index, block),
          selection: generatedSelection(operation),
          coverage: coverageWeights,
        });
      },
    });
};

/** Remember the blocks `operations` aimed at, for the next steps to aim near. */
const touch = (flow: Flow, operations: readonly Operation[]): void => {
  for (const operation of operations) {
    const range = operation["range"] as { blockId?: unknown } | undefined;
    const id = operation["blockId"] ?? range?.blockId;
    if (typeof id === "string") flow.recent.push(id);
  }
  flow.recent.splice(0, Math.max(0, flow.recent.length - 12));
};

/**
 * The batch a step applies: what it draws or, when its flow file pins
 * operations, those (drawn anyway, so the step's later draws stay put).
 * Recorded on the step's trace entry either way.
 */
const randomOperations = (
  flow: Flow,
  blocks: readonly Block[] = blocksOf(flow),
  pick: Picker | ((type: string) => Picker) | undefined = pickerFor(flow),
): Operation[] => {
  const drawn = drawOperations(flow, blocks, pick);
  const pinned = flow.planned?.operations;
  const used =
    pinned === undefined
      ? drawn
      : (fromPositions({
          operations: pinned,
          blocks,
          identities: flow.paragraphIdentities,
        }) as Operation[]);
  if (!swarmIncludesBatch(flow.swarm, used)) {
    throw new TypeError("flow file: pinned operation is disabled by its swarm");
  }
  const traced = flow.trace.at(-1);
  if (traced !== undefined) {
    traced.operations = toPositions(
      used,
      blocks,
      flow.fixtureIds,
    ) as Operation[];
  }
  return used;
};

// A block a flow inserted gets a new id on every run, so a pinned operation
// names it by its position in the story's blocks when the step drew, `@<n>`.
// A fixture block starts with a stable id; direct join receipts explicitly
// remap one that a preceding step retired. Deliberately stale model mistakes
// do not pass through this pinned-flow reference resolution.
const POSITION = /^@(\d+)$/u;

const toPositions = (
  operations: readonly Operation[],
  blocks: readonly Block[],
  fixtureIds: ReadonlySet<string>,
): unknown =>
  mapParagraphBlockIds(operations, (id) => {
    if (fixtureIds.has(id)) return id;
    const index = blocks.findIndex((block) => block.id === id);
    return index === -1 ? id : `@${index}`;
  });

type FromPositionsOptions = {
  operations: readonly unknown[];
  blocks: readonly Block[];
  identities: ReturnType<typeof createParagraphIdentityRemapping>;
};
const fromPositions = ({
  operations,
  blocks,
  identities,
}: FromPositionsOptions): unknown => {
  const liveIds = new Set(blocks.map((block) => block.id));
  return mapParagraphBlockIds(operations, (id) => {
    const index = POSITION.exec(id)?.[1];
    return index === undefined
      ? identities.resolve(id, liveIds)
      : (blocks[Number(index)]?.id ?? id);
  });
};

/** Every block id of every story the reviewer opened with. */
const blockIdsOf = (reviewer: Reviewer): Set<string> =>
  new Set(
    [MAIN, ...secondaryStories(reviewer)].flatMap((story) =>
      blocksOfStory(reviewer, story).map((block) => block.id),
    ),
  );

const drawOperations = (
  flow: Flow,
  blocks: readonly Block[],
  pick: Picker | ((type: string) => Picker) | undefined,
): Operation[] => {
  if (flow.kind === "collisions" && flow.random.chance(0.5)) {
    const names = Object.keys(COLLISIONS);
    const collision = COLLISIONS[flow.random.pick(names)]?.(blocks);
    if (collision && swarmIncludesBatch(flow.swarm, collision))
      return collision;
  }
  const count = 1 + flow.random.int(3);
  const operations: Operation[] = [];
  for (let index = 0; index < count; index += 1) {
    const operation = randomOperation(
      flow.generation === "legacy" ? blocksOf(flow) : blocks,
      flow.mode,
      flow.random,
      {
        generators: generatorsOf(flow.generation),
        pick,
        operationHits: flow.operationHits,
        ...(flow.swarm === undefined ? {} : { types: flow.swarm }),
      },
    );
    if (operation) operations.push(operation);
  }
  return operations;
};

const tool = (flow: Flow, name: string, args: unknown) => {
  const requestedTypes =
    name === "suggest_changes" ? flow.planned?.operationTypes : undefined;
  const operationTypes =
    requestedTypes === undefined
      ? undefined
      : FOLIO_DOCUMENT_OPERATION_TYPES.filter((type) =>
          requestedTypes.includes(type),
        );
  if (
    requestedTypes !== undefined &&
    operationTypes?.length !== requestedTypes.length
  )
    throw new TypeError(
      `Unknown flow operation types: ${JSON.stringify(requestedTypes)}`,
    );
  const bridge = createReviewerBridge(flow.reviewer, { mode: flow.mode });
  const apply = bridge.applyDocumentOperations.bind(bridge);
  // The tool summary deliberately keeps only applied operation IDs. Observe
  // the public bridge's typed result before that summary, without changing it
  // or replacing the bridge's operation-session identity.
  bridge.applyDocumentOperations = (proof) => {
    const result = apply(proof);
    flow.paragraphIdentities.record({
      applied: result.applied,
      mode: proof.batch.mode ?? flow.mode,
    });
    return result;
  };
  return executeFolioToolCallUntyped(
    name,
    args,
    bridge,
    operationTypes === undefined ? {} : { suggestChanges: { operationTypes } },
  );
};

type Receipt = {
  applied: readonly Pick<
    FolioDocumentOperationResult["applied"][number],
    "id"
  >[];
  issues: FolioDocumentOperationResult["issues"];
  receipts: FolioDocumentOperationResult["receipts"];
};

type BatchStepEffect =
  | { type: "batch"; applied: number }
  | { type: "expectedFidelityRefusal" }
  | { type: "expectedRefusal" };

/**
 * The refusal the planned step expects on the engine this scenario runs on;
 * indexing by `ReviewerEngine` keeps the flow format's engines covering it.
 */
const expectedRefusalOf = (flow: Flow): ExpectedRefusal | undefined =>
  flow.planned?.expectedRefusals?.[scenarioEngine()];

/** Whether the planned step needs the document as it was before it ran. */
const keepsBefore = (flow: Flow): boolean =>
  flow.planned?.expectedFidelityRefusal !== undefined ||
  expectedRefusalOf(flow) !== undefined;

type BatchEffectOptions = {
  flow: Flow;
  receipt: Receipt | null;
  before: ReturnType<Reviewer["toDocument"]> | undefined;
  applied: number;
};

const batchEffect = ({
  flow,
  receipt,
  before,
  applied,
}: BatchEffectOptions): BatchStepEffect => {
  const refusal = expectedRefusalOf(flow);
  if (refusal !== undefined) {
    assert.equal(applied, 0, JSON.stringify(receipt));
    assert.ok(
      receipt?.issues.some(
        (issue) =>
          issue.code === refusal.code && issue.message === refusal.message,
      ),
      `Expected the ${refusal.code} refusal "${refusal.message}" in ${JSON.stringify(receipt)}`,
    );
    assert.deepEqual(receipt?.receipts, []);
    assert.deepEqual(flow.reviewer.toDocument(), before);
    return { type: "expectedRefusal" };
  }
  const kind = flow.planned?.expectedFidelityRefusal;
  if (kind === undefined) return { type: "batch", applied };
  // An engine that can apply the edit so that rejecting everything still
  // gives the original back has nothing to refuse: the edit runs as any
  // other, and the flow's rejectAll relation holds it to that. A loss on
  // accepting (a note, a comment, a field, a drawing) is refused always.
  if (kind === "rejectOriginal" && applied > 0)
    return { type: "batch", applied };
  const message =
    kind === "rejectOriginal"
      ? "Reject All would change the original content or formatting."
      : `Accept All would lose a ${kind}.`;
  assert.equal(flow.mode, "tracked-changes");
  assert.equal(receipt?.applied.length, 0, JSON.stringify(receipt));
  assert.ok(
    receipt?.issues.some(
      (issue) => issue.code === "invalidResult" && issue.message === message,
    ),
    `Expected ${message} in ${JSON.stringify(receipt)}`,
  );
  assert.deepEqual(receipt?.receipts, []);
  assert.deepEqual(flow.reviewer.toDocument(), before);
  return { type: "expectedFidelityRefusal" };
};

const isOperation = (value: unknown): value is Operation =>
  typeof value === "object" &&
  value !== null &&
  !Array.isArray(value) &&
  "type" in value &&
  typeof value.type === "string" &&
  (!("id" in value) || typeof value.id === "string" || value.id === undefined);

const GUARDED_TYPES: ReadonlySet<string> = new Set(
  FOLIO_GUARDED_BLOCK_OPERATION_TYPES,
);

/**
 * `operations` as an agent sends them after reading the document: every
 * delete, rewrite or join that names no block content hash names the one the
 * block has now. The flow records the request without it, so a replay on
 * another session reads that session's own.
 */
const withReadHashes = (flow: Flow, operations: unknown): unknown => {
  if (!Array.isArray(operations)) return operations;
  const { anchors } = flow.reviewer.snapshot();
  return operations.map((operation: unknown) => {
    if (
      !isOperation(operation) ||
      !GUARDED_TYPES.has(operation.type) ||
      "precondition" in operation ||
      !("blockId" in operation) ||
      typeof operation.blockId !== "string" ||
      !Object.hasOwn(anchors, operation.blockId)
    )
      return operation;
    const anchor = anchors[operation.blockId];
    return anchor === undefined
      ? operation
      : {
          ...operation,
          precondition: { blockContentHash: anchor.contentHash },
        };
  });
};

/**
 * Ids for a `suggest_changes` request's operations, unique within the flow:
 * the reviewer remembers every id it applied, and an id resent with a
 * different operation refuses the whole call, so ids that restart per call
 * would refuse every later request on the same reviewer.
 */
const identifySuggestedOperations = (
  input: unknown,
  step: number,
): AppliedOperation[] | null => {
  if (!Array.isArray(input)) return null;
  const candidates: unknown[] = input;
  if (!candidates.every(isOperation)) return null;
  return candidates.map((operation, index) =>
    identifyOperation(operation, `s${step}-${index + 1}`),
  );
};

/** The operations a receipt says applied, in request order. */
const appliedOf = (
  operations: readonly AppliedOperation[],
  receipt: Receipt | null,
) => {
  const ids = new Set(receipt?.applied.map(({ id }) => id));
  return {
    applied: operations.filter((operation) => ids.has(String(operation["id"]))),
    attempted: operations,
  };
};

const assertAppliedCount = (flow: Flow, applied: number, receipt: unknown) => {
  const expectedApplied = flow.planned?.expectedApplied;
  if (expectedApplied !== undefined && applied !== expectedApplied)
    throw new Error(
      `step ${flow.log.length - 1}: expected ${expectedApplied} applied operations, got ${applied}; receipt ${JSON.stringify(receipt)}; ${flow.log.at(-1)}`,
    );
};

/**
 * `suggest_changes` with ids on its operations, checked against what they
 * asked; returns the applied count or an observed expected refusal.
 */
const suggestChecked = async (
  flow: Flow,
  args: { operations: unknown },
  entry: string,
): Promise<BatchStepEffect> => {
  const asked = identifySuggestedOperations(args.operations, flow.log.length);
  const operations = asked ?? args.operations;
  const done = record(
    flow,
    `${entry} ${JSON.stringify({ ...args, operations })}`,
  );
  const before = keepsBefore(flow) ? flow.reviewer.toDocument() : undefined;
  const reading = flow.reviewer.fork();
  const pre = await capture(flow.reviewer, flow.mode, { step: flow.session });
  const result = tool(flow, "suggest_changes", {
    ...args,
    operations: withReadHashes(flow, operations),
  });
  const receipt = result.ok ? (result.result as Receipt) : null;
  done(
    receipt
      ? `applied ${receipt.applied.length}`
      : `refused: ${result.ok ? "" : result.error}`,
  );
  if (asked === null && (receipt?.applied.length ?? 0) > 0)
    throw new Error("suggest_changes applied a malformed operation request");
  touch(flow, asked ?? []);
  const outcome = appliedOf(asked ?? [], receipt);
  assertAppliedCount(flow, outcome.applied.length, receipt);
  await assertBatchRequested({
    before: reading,
    pre,
    after: flow.reviewer,
    operations: (asked ?? []) as never,
    outcome,
    mode: flow.mode,
    step: flow.session,
    context: `step ${flow.log.length - 1}`,
  });
  return batchEffect({
    flow,
    receipt,
    before,
    applied: outcome.applied.length,
  });
};

/** Record what a step is about to do; `outcome` completes the entry. */
const record = (flow: Flow, entry: string) => {
  flow.log.push(entry);
  return (outcome: string): void => {
    flow.log[flow.log.length - 1] = `${entry} → ${outcome}`;
  };
};

/** The stories besides the body. */
const secondaryStories = (reviewer: Reviewer): FolioDocumentStoryHandle[] =>
  reviewer
    .listStories()
    .map((story) => story.handle)
    .filter((handle) => handle.type !== "main");

/** One core batch, checked against what it asked; returns how many operations applied. */
const coreBatchStep = async (
  flow: Flow,
  story: FolioDocumentStoryHandle,
  operations: readonly Operation[],
  entry: string,
): Promise<BatchStepEffect> => {
  const drawnAtomic = flow.random.chance(0.5);
  const atomic = flow.planned?.atomic ?? drawnAtomic;
  const traced = flow.trace.at(-1);
  if (traced === undefined)
    throw new Error("A core batch has no recorded flow step");
  traced.atomic = atomic;
  const batch = { ...coreBatch(operations, flow.mode), atomic };
  const done = record(
    flow,
    `${entry} (atomic: ${batch.atomic}) ${JSON.stringify(operations)}`,
  );
  const before = keepsBefore(flow) ? flow.reviewer.toDocument() : undefined;
  const reading = flow.reviewer.fork();
  const pre = await capture(flow.reviewer, flow.mode, {
    story,
    step: flow.session,
  });
  const result =
    story.type === "main"
      ? flow.reviewer.applyDocumentOperations(batch as never, {
          undefinedReferences: "refuse",
        })
      : flow.reviewer.applyDocumentOperationsToStory({
          undefinedReferences: "refuse",
          story,
          batch: batch as never,
        });
  done(`applied ${result.applied.length}, skipped ${result.skipped.length}`);
  touch(flow, operations);
  const outcome = appliedOf(batch.operations, result);
  assertAppliedCount(flow, outcome.applied.length, result);
  await assertBatchRequested({
    before: reading,
    pre,
    after: flow.reviewer,
    operations: batch.operations as never,
    outcome,
    mode: flow.mode,
    atomic,
    story,
    step: flow.session,
    context: `step ${flow.log.length - 1}`,
  });
  flow.paragraphIdentities.record({
    applied: result.applied,
    mode: flow.mode,
  });
  return batchEffect({
    flow,
    receipt: result,
    before,
    applied: outcome.applied.length,
  });
};

/**
 * What a step came to: a batch and how many of its operations applied, a
 * model mistake (refused by design), a step with nothing to act on, or a
 * review or session step.
 */
export type StepEffect =
  BatchStepEffect | { type: "mistake" } | { type: "skipped" } | { type: "ran" };

const SKIPPED = { type: "skipped" } as const satisfies StepEffect;
const RAN = { type: "ran" } as const satisfies StepEffect;

/**
 * One step: drawn from the flow's generator, or the one a flow file planned,
 * whose generator resumes at the position it recorded.
 */
const step = async (flow: Flow, planned?: FlowStep): Promise<StepEffect> => {
  for (const block of blocksOf(flow)) flow.seenIds.add(block.id);
  let action: Action;
  if (planned === undefined) {
    action = flow.random.pick(actionsOf(flow.generation));
  } else {
    action = planned.action;
    flow.random = createRandom(planned.seed);
  }
  flow.planned = planned;
  flow.trace.push({
    action,
    seed: flow.random.state(),
    ...(planned?.operationTypes === undefined
      ? {}
      : { operationTypes: planned.operationTypes }),
    ...(planned?.expectedApplied === undefined
      ? {}
      : { expectedApplied: planned.expectedApplied }),
    ...(planned?.expectedFidelityRefusal === undefined
      ? {}
      : { expectedFidelityRefusal: planned.expectedFidelityRefusal }),
    ...(planned?.expectedRefusals === undefined
      ? {}
      : { expectedRefusals: planned.expectedRefusals }),
  });
  const { random } = flow;
  switch (action) {
    case "suggest_changes": {
      return suggestChecked(
        flow,
        { operations: randomOperations(flow) },
        action,
      );
    }
    case "core batch": {
      return coreBatchStep(flow, MAIN, randomOperations(flow), action);
    }
    case "story batch": {
      const stories = secondaryStories(flow.reviewer);
      if (stories.length === 0) {
        return coreBatchStep(flow, MAIN, randomOperations(flow), "core batch");
      }
      const story = random.pick(stories);
      const blocks = blocksOfStory(flow.reviewer, story);
      const operations = randomOperations(flow, blocks, pickerFor(flow, story));
      return coreBatchStep(
        flow,
        story,
        operations,
        `story batch in ${JSON.stringify(story)}`,
      );
    }
    case "mistake": {
      const [name, build] = random.pick(Object.entries(MISTAKES));
      const args = build(blocksOf(flow), random, [...flow.seenIds]);
      if (typeof args === "object" && args !== null && "operations" in args) {
        await suggestChecked(flow, args, `${action} ${name}`);
        return { type: "mistake" };
      }
      const done = record(flow, `${action} ${name} ${JSON.stringify(args)}`);
      const result = tool(flow, "suggest_changes", args);
      done(result.ok ? "ok" : "refused");
      return { type: "mistake" };
    }
    case "add_comment": {
      const blocks = blocksOf(flow).filter((block) => block.text.length > 0);
      if (blocks.length === 0) {
        record(flow, `${action} skipped`);
        return SKIPPED;
      }
      const pick = pickerFor(flow);
      const picker = typeof pick === "function" ? pick("commentOnBlock") : pick;
      const block = picker?.block(blocks) ?? random.pick(blocks);
      const done = record(flow, `${action} on ${block.id}`);
      const result = tool(flow, "add_comment", {
        blockId: block.id,
        text: sentence(random),
      });
      done(result.ok ? "ok" : result.error);
      return RAN;
    }
    case "reply and resolve": {
      const comments = flow.reviewer.getComments();
      if (comments.length === 0) {
        record(flow, `${action} skipped`);
        return SKIPPED;
      }
      const comment = random.pick(comments);
      record(flow, `${action} ${comment.id}`);
      tool(flow, "reply_comment", {
        commentId: String(comment.id),
        text: sentence(random),
      });
      tool(flow, "resolve_comment", {
        commentId: String(comment.id),
        reopen: comment.done,
      });
      return RAN;
    }
    case "accept one":
    case "reject one": {
      const changes = flow.reviewer.getChanges();
      if (changes.length === 0) {
        record(flow, `${action} skipped`);
        return SKIPPED;
      }
      const change = random.pick(changes);
      const done = record(flow, `${action} ${change.type} ${change.id}`);
      const resolved =
        action === "accept one"
          ? flow.reviewer.acceptChange(change)
          : flow.reviewer.rejectChange(change);
      done(String(resolved));
      return RAN;
    }
    case "accept by author":
    case "reject by author": {
      // One author's changes, the rest left pending.
      const authors = [
        ...new Set(flow.reviewer.getChanges().map((change) => change.author)),
      ].sort();
      if (authors.length === 0) {
        record(flow, `${action} skipped`);
        return SKIPPED;
      }
      const author = random.pick(authors);
      const done = record(flow, `${action} ${JSON.stringify(author)}`);
      done(
        resolveEach(flow, action.startsWith("accept"), () =>
          flow.reviewer.getChanges({ author }),
        ),
      );
      return RAN;
    }
    case "accept range":
    case "reject range": {
      // A run of neighbouring changes, as a selection over several resolves them.
      const changes = flow.reviewer.getChanges();
      if (changes.length === 0) {
        record(flow, `${action} skipped`);
        return SKIPPED;
      }
      const start = random.int(changes.length);
      const ids = new Set(
        changes.slice(start, start + 2 + random.int(3)).map(({ id }) => id),
      );
      const done = record(flow, `${action} ${[...ids].join(",")}`);
      done(
        resolveEach(flow, action.startsWith("accept"), () =>
          flow.reviewer.getChanges().filter(({ id }) => ids.has(id)),
        ),
      );
      return RAN;
    }
    case "accept all":
    case "reject all": {
      const done = record(flow, action);
      const accept = action === "accept all";
      const expected = await captureResolution(
        flow.reviewer,
        flow.mode,
        accept ? "accept" : "reject",
      );
      done(
        String(
          (accept ? flow.reviewer.acceptAll() : flow.reviewer.rejectAll())
            .resolved,
        ),
      );
      await assertResolvedTo(
        flow.reviewer,
        expected,
        `step ${flow.log.length - 1}`,
      );
      return RAN;
    }
    case "save and reopen": {
      record(flow, action);
      const { reopened } = await saveAndReopen(
        flow.reviewer,
        "save and reopen",
        saveOptions(flow),
      );
      flow.reviewer = reopened;
      flow.session = "reopened";
      return RAN;
    }
    case "new reviewer": {
      // Another person opens the saved file and carries on under their name.
      record(flow, action);
      const { bytes } = await saveAndReopen(
        flow.reviewer,
        action,
        saveOptions(flow),
      );
      flow.reviewer = await openReviewer(bytes, SECOND_REVIEWER);
      flow.session = "newReviewer";
      return RAN;
    }
    case "selective save": {
      // The patching save the editor uses; the same reviewer keeps working after it.
      const done = record(flow, action);
      const result = await flow.reviewer.save({ repack: "refuse" });
      done(
        result.type === "selective" ? "selective" : `refused: ${result.reason}`,
      );
      if (result.type !== "selective") return RAN;
      const reopened = await openReviewer(new Uint8Array(result.buffer));
      if (saveOptions(flow).compare !== false) {
        assertReopenedShows({
          reviewer: flow.reviewer,
          reopened,
          expected: visibleState(flow.reviewer),
          context: `step ${flow.log.length - 1}: selective save`,
        });
      }
      return RAN;
    }
  }
};

export const SECOND_REVIEWER = "Second Reviewer";

/**
 * Resolve, one at a time, the changes `pending` lists, reading it again after
 * each (resolving one can fold or retire another); a change that stays
 * pending is tried once. Says how many resolved and how many were held.
 */
const resolveEach = (
  flow: Flow,
  accept: boolean,
  pending: () => ReturnType<Reviewer["getChanges"]>,
): string => {
  const tried = new Set<number>();
  let resolved = 0;
  for (;;) {
    const change = pending().find(({ id }) => !tried.has(id));
    if (change === undefined) break;
    tried.add(change.id);
    if (
      accept
        ? flow.reviewer.acceptChange(change)
        : flow.reviewer.rejectChange(change)
    )
      resolved += 1;
  }
  return `resolved ${resolved} of ${tried.size}`;
};

/**
 * `"suggested"` edits stay out of the package until accepted, so while any
 * are pending the saved package is not what the reviewer shows; it must still
 * save, reopen and read alike.
 */
const saveOptions = (flow: Flow) =>
  flow.mode === "suggested" && holdsPendingSuggestions(flow.reviewer)
    ? { compare: false }
    : {};

// ---------------------------------------------------------------------------
// Step checks
// ---------------------------------------------------------------------------

/** What a check after a step sees. `saved` saves and reopens once per step, however many checks ask. */
export type StepContext = {
  flow: Flow;
  /** The step's index in the flow. */
  index: number;
  /** `step <index>`, for messages. */
  label: string;
  saved: () => Promise<{ bytes: Uint8Array; reopened: Reviewer }>;
};

/** A check every flow runs after every step; throw to fail the flow. */
export type StepCheck = {
  name: string;
  check: (context: StepContext) => void | Promise<void>;
};

/** The texts of every story besides the body, by handle. */
const storyTexts = (reviewer: Reviewer): Record<string, string[]> =>
  Object.fromEntries(
    secondaryStories(reviewer).map((handle) => [
      JSON.stringify(handle),
      blocksOfStory(reviewer, handle).map((block) => block.text),
    ]),
  );

/**
 * The checks after every step, in order. Add one here to run it in every
 * flow; `saved()` shares the step's save.
 */
export const STEP_CHECKS: StepCheck[] = [
  {
    name: "story trailers enumerate the live story inventory",
    check: ({ flow }) => assertStoryInventory(flow.reviewer),
  },
  {
    name: "the package saves and reopens to what the reviewer shows",
    check: async ({ saved }) => {
      await saved();
    },
  },
  {
    name: "every reader of the saved package agrees",
    check: async ({ saved, label }) =>
      assertReadersAgree((await saved()).bytes, label),
  },
  {
    // Headers, footers and notes are not in `visibleState`; their blocks
    // reopen as the reviewer shows them. Suggestions stay out of the package.
    name: "every header, footer and note reopens as the reviewer shows it",
    check: async ({ flow, saved, label }) => {
      if (flow.mode === "suggested") return;
      const { reopened } = await saved();
      const want = storyTexts(flow.reviewer);
      const got = storyTexts(reopened);
      if (JSON.stringify(got) !== JSON.stringify(want)) {
        throw new Error(
          `${label}: a story reopens as something else than the reviewer showed\n  expected ${JSON.stringify(want)}\n  got      ${JSON.stringify(got)}`,
        );
      }
    },
  },
];

// ---------------------------------------------------------------------------
// Running a flow
// ---------------------------------------------------------------------------

/** The fixtures a flow of `kind` and `generation` picks from. */
const flowFixtures = (
  kind: FlowKind,
  generation: Generation,
): Record<string, () => Promise<Uint8Array>> => {
  if (generation === "grammar") {
    // The document is drawn from the seed (support/fixture-spec.ts), not picked.
    return {
      [GRAMMAR_FIXTURE]: () =>
        Promise.reject(new TypeError("a grammar fixture renders its spec")),
    };
  }
  if (generation === "legacy") {
    // Readers write a merged-cell table as HTML, which the reader comparison
    // does not parse; the collision scenarios cover that fixture.
    return kind === "random"
      ? FIXTURES
      : { ...FIXTURES, emoji: COLLISION_FIXTURES.emoji };
  }
  return { ...FIXTURES, emoji: COLLISION_FIXTURES.emoji, ...STORY_FIXTURES };
};

export type FlowOptions = {
  generation?: Generation;
  /** Explicit fixtures are never added to the ordinary seeded fixture selection. */
  fixture?: PublicCorpusFixture | typeof LARGE_DOCUMENT_FIXTURE;
  swarm?: "enabled" | "disabled";
};

/** The fixture and mode a seed's flow runs on. */
export const describeFlow = (
  seed: number,
  kind: FlowKind = "random",
  { generation = "targeted" }: FlowOptions = {},
): { fixture: string; mode: Mode } => {
  const random = createRandom(seed);
  const fixture = random.pick(Object.keys(flowFixtures(kind, generation)));
  return { fixture, mode: random.pick(MODES) };
};

/**
 * A finished flow: what it ran, as a flow file, what each step came to, its
 * signature if asked for and its final saved package if asked for.
 */
export type FlowRun = {
  flow: FlowFile;
  effects: StepEffect[];
  signature: string[];
  saved?: Uint8Array;
};

/**
 * The steps of a run that did nothing: a batch none of whose operations
 * applied, or a step that found nothing to act on. A checked-in flow with
 * one passes without exercising what it guards, as one whose ids drifted
 * from the fixture does.
 */
export const vacuousSteps = ({ effects }: FlowRun): number[] =>
  effects.flatMap((effect, index) => {
    switch (effect.type) {
      case "batch":
        return effect.applied === 0 ? [index] : [];
      case "skipped":
        return [index];
      case "expectedFidelityRefusal":
      case "expectedRefusal":
      case "mistake":
      case "ran":
        return [];
      default: {
        const unhandled: never = effect;
        throw new Error(`Unhandled step effect ${JSON.stringify(unhandled)}`);
      }
    }
  });

/** A flow that failed; `flow` holds its steps up to the one that failed. */
export class FlowError extends Error {
  flow: FlowFile;
  constructor(message: string, options: { cause: unknown; flow: FlowFile }) {
    super(message, { cause: options.cause });
    this.flow = options.flow;
  }
}

export type RunOptions = {
  /** Additional invariants over each real generated step. */
  checks?: readonly StepCheck[];
  /** Collect the flow's signature as it runs: coverage cells, step outcomes, structures. */
  signature?: boolean;
  /** Save the finished flow and return the package, as a sample. */
  captureSaved?: boolean;
};

/** A few buckets, so a count reads as a shape rather than a number. */
const bucket = (count: number): string => {
  if (count < 2) return String(count);
  return count < 4 ? "2-3" : "4+";
};

/**
 * The document's structure after a step, coarse enough to repeat: which
 * block kinds and target features the body has, which change types are
 * pending and roughly how many comments there are.
 */
const structureOf = (reviewer: Reviewer): string => {
  const features = new Set<string>();
  for (const found of featureIndex(reviewer).features.values()) {
    for (const feature of found) features.add(feature);
  }
  const kinds = new Set(
    reviewer.getContent().map((block) => String(block.kind)),
  );
  const changes = reviewer.getChanges();
  const changeTypes = new Set(changes.map((change) => String(change.type)));
  return [
    [...kinds].sort().join("+"),
    [...features].sort().join("+"),
    `changes ${[...changeTypes].sort().join("+") || "none"} ${bucket(changes.length)}`,
    `comments ${bucket(reviewer.getComments().length)}`,
  ].join(" | ");
};

/** What a step's log entry says came of it, without its generated values. */
const outcomeOf = (entry: string): string => {
  const arrow = entry.lastIndexOf(" → ");
  return arrow === -1 ? "done" : normalizeAssertion(entry.slice(arrow + 3));
};

type Plan = {
  seed: number;
  kind: FlowKind;
  generation: Generation;
  fixture: string;
  mode: Mode;
  random: Random;
  steps: number;
  planned?: readonly FlowStep[];
  swarm?: string[];
  weights?: FeatureCoverage;
  /** Where the flow came from, for its flow file. */
  origin?: string;
  /** A grammar flow's document. */
  fixtureSpec?: FixtureSpec;
};

type LoadFixtureOptions = Pick<
  FlowFile,
  "fixture" | "kind" | "generation" | "fixtureSpec"
>;

const loadFixture = async ({
  fixture,
  kind,
  generation,
  fixtureSpec,
}: LoadFixtureOptions): Promise<Uint8Array> => {
  if (fixture === GRAMMAR_FIXTURE) {
    if (fixtureSpec === undefined)
      throw new TypeError("a grammar flow needs its fixtureSpec");
    const { bytes, paraIds } = await renderFixtureSpec(fixtureSpec);
    return pinFixtureParaIds(bytes, paraIds);
  }
  if (fixture === LARGE_DOCUMENT_FIXTURE) return largeDocument();
  if (fixture === IMPORTED_MOVE_FIXTURE) return importedMoveDocument();
  if (fixture === LINE_BREAK_FIXTURE) return lineBreakDocument();
  if (isPublicCorpusFixture(fixture)) return loadPublicCorpusFixture(fixture);
  const load = flowFixtures(kind, generation)[fixture];
  if (load === undefined) {
    throw new TypeError(`${kind} flow (${generation}): no fixture ${fixture}`);
  }
  return await load();
};

/**
 * The fixture block ids a flow may name verbatim: a public-corpus file's own
 * ids, or the paraIds the fixture's model carried (support/documents.ts
 * `pinnedParaIdsOf`). Any other id was minted while the fixture was built (a
 * reviewer edit's new paragraph) and differs between runs, so a flow names
 * that block by position.
 */
const stableFixtureIds = async (
  fixture: string,
  bytes: Uint8Array,
): Promise<Set<string>> => {
  const ids = blockIdsOf(await openReviewer(bytes));
  if (isPublicCorpusFixture(fixture)) return ids;
  const pinned = pinnedParaIdsOf(bytes);
  return new Set([...ids].filter((id) => pinned.has(id)));
};

/**
 * The block ids `flow` names verbatim that its fixture, built now, does not
 * open with as stable ids: the references a replay would no longer resolve.
 */
export const unstableFixtureRefs = async (
  flow: FlowFile,
): Promise<string[]> => {
  const stable = await stableFixtureIds(flow.fixture, await loadFixture(flow));
  const refs = new Set<string>();
  for (const { operations } of flow.steps) {
    mapParagraphBlockIds(operations ?? [], (id) => {
      if (!POSITION.test(id) && !stable.has(id)) refs.add(id);
      return id;
    });
  }
  return [...refs];
};

const execute = async (plan: Plan, options: RunOptions): Promise<FlowRun> => {
  const { seed, kind, generation, fixture, mode, fixtureSpec } = plan;
  const generators = generatorsOf(generation);
  registerFeatureOperations(Object.keys(generators));
  if (
    plan.swarm !== undefined &&
    (plan.swarm.length === 0 ||
      new Set(plan.swarm).size !== plan.swarm.length ||
      plan.swarm.some(
        (type) => !Object.hasOwn(generators, type) || !supports(type, mode),
      ))
  ) {
    throw new TypeError(
      "flow file: swarm contains an unknown or unsupported operation kind",
    );
  }
  const bytes = await loadFixture({ fixture, kind, generation, fixtureSpec });
  // Saves are held to the validity of the package the flow opened.
  await setSourcePackage(bytes);
  const weights =
    plan.weights === undefined ? undefined : parseFeatureCoverage(plan.weights);
  const flow: Flow = {
    reviewer: await openReviewer(bytes),
    mode,
    random: plan.random,
    seenIds: new Set(),
    log: [],
    kind,
    generation,
    recent: [],
    session: "fresh",
    trace: [],
    planned: undefined,
    // Read from a reviewer of its own, so the flow's never serves an extra read.
    fixtureIds: await stableFixtureIds(fixture, bytes),
    paragraphIdentities: createParagraphIdentityRemapping(),
    swarm: plan.swarm,
    weights,
    operationHits:
      weights === undefined ? undefined : featureOperationHits(weights),
  };
  const { log } = flow;
  const file = (): FlowFile => ({
    version: 1,
    kind,
    generation,
    fixture,
    mode,
    seed,
    steps: flow.trace,
    ...(plan.swarm === undefined ? {} : { swarm: plan.swarm }),
    ...(weights === undefined ? {} : { weights }),
    ...(plan.origin === undefined ? {} : { origin: plan.origin }),
    ...(fixtureSpec === undefined
      ? {}
      : { fixtureSpec, fixtureDigest: fixtureSpecDigest(fixtureSpec) }),
  });
  const signature = new Set<string>();
  let captured: Uint8Array | undefined;
  const stopObserving = options.signature
    ? observeHits((key, applied) =>
        signature.add(`cell ${key} ${applied ? "applied" : "refused"}`),
      )
    : () => {};
  // Metamorphic relations (support/metamorphic.ts), checked after every step.
  const relations = await startRelations({
    fixture: bytes,
    reviewer: flow.reviewer,
    mode,
    seed,
  });
  const checks: StepCheck[] = [
    ...STEP_CHECKS,
    ...(options.checks ?? []),
    {
      name: "metamorphic relations",
      check: async ({ flow: current, saved, label }) =>
        relations.afterStep(current.reviewer, await saved(), label),
    },
  ];
  const effects: StepEffect[] = [];
  try {
    for (let index = 0; index < plan.steps; index += 1) {
      effects.push(await step(flow, plan.planned?.[index]));
      const label = `step ${index}`;
      let saved: Promise<{ bytes: Uint8Array; reopened: Reviewer }> | undefined;
      const context: StepContext = {
        flow,
        index,
        label,
        saved: () =>
          (saved ??= saveAndReopen(flow.reviewer, label, saveOptions(flow))),
      };
      for (const { check } of checks) await check(context);
      if (options.signature) {
        const action = flow.trace.at(-1)?.action ?? "";
        signature.add(`step ${action}: ${outcomeOf(log.at(-1) ?? "")}`);
        signature.add(`structure ${structureOf(flow.reviewer)}`);
      }
    }
    await relations.finish();
    if (options.captureSaved) {
      captured = (
        await saveAndReopen(flow.reviewer, "final sample", saveOptions(flow))
      ).bytes;
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    throw new FlowError(
      [
        `${kind} flow (${generation}) with seed ${seed} (${fixture} / ${mode}) failed at step ${log.length - 1}:`,
        ...log.map((entry, index) => `  ${index}. ${entry}`),
        message,
      ].join("\n"),
      { cause: error, flow: file() },
    );
  } finally {
    stopObserving();
  }
  return {
    flow: file(),
    effects,
    signature: [...signature].sort(),
    ...(captured === undefined ? {} : { saved: captured }),
  };
};

/** Run one seeded flow of `steps` steps; a failure names the step and its log. */
export const runFlow = (
  seed: number,
  steps: number,
  kind: FlowKind = "random",
  {
    generation = "targeted",
    fixture: explicitFixture,
    swarm = process.env["FOLIO_SCENARIO_SWARM"] === "1"
      ? "enabled"
      : "disabled",
    ...options
  }: FlowOptions & RunOptions = {},
): Promise<FlowRun> => {
  const random = createRandom(seed);
  const drawnFixture = random.pick(Object.keys(flowFixtures(kind, generation)));
  if (generation === "grammar" && explicitFixture !== undefined)
    throw new TypeError("a grammar flow draws its own fixture");
  const fixture = explicitFixture ?? drawnFixture;
  const mode = random.pick(MODES);
  const enabled =
    swarm === "enabled"
      ? drawSwarm(
          seed,
          Object.keys(generatorsOf(generation)).filter((type) =>
            supports(type, mode),
          ),
        )
      : undefined;
  const weights = processFeatureWeights();
  return execute(
    {
      seed,
      kind,
      generation,
      fixture,
      mode,
      random,
      steps,
      ...(enabled === undefined ? {} : { swarm: enabled }),
      ...(weights === undefined ? {} : { weights }),
      ...(generation === "grammar"
        ? { fixtureSpec: drawFixtureSpec(seed) }
        : {}),
      origin: `${kind} flow seed ${seed}`,
    },
    options,
  );
};

/** Replay a flow file step by step; a failure names the step and its log. */
export const runFlowFile = (
  file: FlowFile,
  options: RunOptions = {},
): Promise<FlowRun> => {
  const mode = MODES.find((candidate) => candidate === file.mode);
  if (mode === undefined) {
    return Promise.reject(
      new TypeError(`flow file: unknown mode ${file.mode}`),
    );
  }
  return execute(
    {
      seed: file.seed,
      kind: file.kind,
      generation: file.generation,
      fixture: file.fixture,
      mode,
      random: createRandom(file.seed),
      steps: file.steps.length,
      planned: file.steps,
      ...(file.swarm === undefined ? {} : { swarm: file.swarm }),
      ...(file.weights === undefined ? {} : { weights: file.weights }),
      ...(file.origin === undefined ? {} : { origin: file.origin }),
      ...(file.fixtureSpec === undefined
        ? {}
        : { fixtureSpec: file.fixtureSpec }),
    },
    options,
  );
};
