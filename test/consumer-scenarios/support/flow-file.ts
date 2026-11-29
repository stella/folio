/**
 * Flow files: a fuzz flow as data, so it can be replayed without its seed,
 * shrunk step by step, stored in a corpus and mutated.
 *
 * A seeded flow (support/fuzz.ts) draws its fixture, its mode and each step
 * from one generator. A flow file records, per step, the action and the
 * generator's position after the action was drawn (`seed`); replaying the
 * step resumes the generator there, so the step draws what it drew in the
 * seeded run as long as the document is the same. Removing an earlier step
 * changes the document, and the step then draws against what is there. A
 * step may also carry the exact `operations` it applies (a shrunk flow
 * does): the step still draws, to keep its later draws in place, and applies
 * these instead. Imports nothing from folio, so scripts can read it too.
 */

import { createHash } from "node:crypto";

import {
  type FeatureCoverage,
  parseFeatureCoverage,
} from "./feature-coverage.ts";
import {
  type FixtureSpec,
  fixtureSpecDigest,
  GRAMMAR_FIXTURE,
  parseFixtureSpec,
} from "./fixture-spec.ts";

export const FLOW_KINDS = ["random", "collisions"] as const;
export type FlowKind = (typeof FLOW_KINDS)[number];

export const GENERATIONS = ["targeted", "legacy", "grammar"] as const;
/** How a flow draws its steps; see support/fuzz.ts. */
export type Generation = (typeof GENERATIONS)[number];

/** The steps a legacy flow draws from, in draw order (the order is part of every seed). */
export const LEGACY_ACTIONS = [
  "suggest_changes",
  "suggest_changes",
  "core batch",
  "mistake",
  "add_comment",
  "reply and resolve",
  "accept one",
  "reject one",
  "accept all",
  "reject all",
  "save and reopen",
] as const;

/**
 * A targeted flow's steps: the legacy ones, edits aimed at a header, footer
 * or note, and two more session changes (one step in five changes session).
 */
export const TARGETED_ACTIONS = [
  ...LEGACY_ACTIONS,
  "story batch",
  "story batch",
  "new reviewer",
  "selective save",
] as const;

/**
 * A grammar flow's steps (support/fixture-spec.ts draws its document): the
 * targeted ones and partial review, which resolves the changes of one
 * author, or a run of neighbouring changes, and leaves the rest pending.
 */
export const GRAMMAR_ACTIONS = [
  ...TARGETED_ACTIONS,
  "accept by author",
  "reject by author",
  "accept range",
  "reject range",
] as const;

export type Action = (typeof GRAMMAR_ACTIONS)[number];

const ACTIONS: ReadonlySet<string> = new Set(GRAMMAR_ACTIONS);

/** The steps a flow of `generation` draws from, in draw order. */
export const actionsOf = (generation: Generation): readonly Action[] => {
  switch (generation) {
    case "legacy":
      return LEGACY_ACTIONS;
    case "targeted":
      return TARGETED_ACTIONS;
    case "grammar":
      return GRAMMAR_ACTIONS;
  }
};

/** The steps that draw a batch of operations, which a step may pin. */
export const BATCH_ACTIONS: ReadonlySet<Action> = new Set([
  "suggest_changes",
  "core batch",
  "story batch",
]);

const FIDELITY_REFUSALS = [
  "note",
  "drawing",
  "field",
  "comment",
  "rejectOriginal",
] as const;
type FidelityRefusal = (typeof FIDELITY_REFUSALS)[number];

/** The engines a scenario replays on (support/documents.ts `ReviewerEngine`). */
export const FLOW_ENGINES = ["canonical"] as const;
export type FlowEngine = (typeof FLOW_ENGINES)[number];

/** A refusal a pinned batch must meet: the issue code and message it reports. */
export type ExpectedRefusal = { code: string; message: string };

export type FlowStep = {
  action: Action;
  /** The generator's position when the step starts drawing. */
  seed: number;
  /** The operations a batch step applies instead of the ones it draws. */
  operations?: Record<string, unknown>[];
  /** The core batch's atomicity, pinned independently of generator draws. */
  atomic?: boolean;
  /** Explicit tool operation types for a suggest_changes step. */
  operationTypes?: string[];
  /** Require every pinned operation to apply, rather than just a nonempty batch. */
  expectedApplied?: number;
  /**
   * Require this pinned edit to report a specific review fidelity refusal.
   * `rejectOriginal` also admits an edit that applies, which the flow's
   * rejectAll relation then holds to giving the original back.
   */
  expectedFidelityRefusal?: FidelityRefusal;
  /**
   * Engines on which this pinned batch is refused by design, each with the
   * issue it reports; nothing applies and the document stays as it was. Any
   * other outcome on that engine fails the step.
   */
  expectedRefusals?: Partial<Record<FlowEngine, ExpectedRefusal>>;
};

/** Replace a step's operations and keep operation-count assertions bound to that list. */
export const rebindStepOperations = (
  step: FlowStep,
  operations: FlowStep["operations"],
): FlowStep => {
  const {
    expectedApplied: _expectedApplied,
    expectedFidelityRefusal: _expectedFidelityRefusal,
    expectedRefusals: _expectedRefusals,
    operations: _operations,
    ...rest
  } = step;
  return {
    ...rest,
    ...(operations === undefined ? {} : { operations }),
    ...(step.expectedApplied === undefined || operations === undefined
      ? {}
      : { expectedApplied: operations.length }),
  };
};

/**
 * `steps` with outcome expectations (an applied count, a fidelity refusal, a
 * per-engine refusal) only where they replay `parent`'s own history: the step
 * and every step before it are the parent's. An expectation states what
 * happens after exactly that history; once an earlier step moves, goes or
 * changes, it may be false. From the first changed step on, steps keep their
 * pinned operations but not the expectations.
 */
export const keepExpectationsOnParentHistory = (
  parent: readonly FlowStep[],
  steps: readonly FlowStep[],
): FlowStep[] => {
  const shared = steps.findIndex((step, index) => step !== parent[index]);
  return steps.map((step, index) => {
    if (shared === -1 || index < shared) return step;
    const {
      expectedApplied: _expectedApplied,
      expectedFidelityRefusal: _expectedFidelityRefusal,
      expectedRefusals: _expectedRefusals,
      ...rest
    } = step;
    return rest;
  });
};

export type FlowFile = {
  version: 1;
  kind: FlowKind;
  generation: Generation;
  fixture: string;
  mode: string;
  /** The seed the flow's metamorphic relations sample with (a seeded flow's own seed). */
  seed: number;
  steps: FlowStep[];
  /** Generated operation kinds enabled for this swarm; absent means all kinds. */
  swarm?: string[];
  /** Exact generation input, so replay never depends on a later coverage cache. */
  weights?: FeatureCoverage;
  /** What the flow is: the seed it was drawn from, a corpus mutation, a shrink. */
  origin?: string;
  /** For a checked-in flow: what it guards. */
  title?: string;
  /**
   * A grammar flow's document, by value (support/fixture-spec.ts), so a
   * shrunk fixture replays without the seed that drew it.
   */
  fixtureSpec?: FixtureSpec;
  /** `fixtureSpecDigest(fixtureSpec)`, checked on read. */
  fixtureDigest?: string;
};

const isRecord = (value: unknown): value is Record<string, unknown> =>
  typeof value === "object" && value !== null && !Array.isArray(value);

const isUint32 = (value: unknown): value is number =>
  typeof value === "number" &&
  Number.isInteger(value) &&
  value >= 0 &&
  value < 2 ** 32;

const isExpectedRefusal = (value: unknown): value is ExpectedRefusal =>
  isRecord(value) &&
  Object.keys(value).length === 2 &&
  typeof value["code"] === "string" &&
  value["code"].length > 0 &&
  typeof value["message"] === "string" &&
  value["message"].length > 0;

const parseExpectedRefusals = (
  value: unknown,
  index: number,
): FlowStep["expectedRefusals"] => {
  if (value === undefined) return undefined;
  if (!isRecord(value) || Object.keys(value).length === 0)
    throw new TypeError(
      `flow step ${index}: expectedRefusals needs at least one engine`,
    );
  const refusals: Partial<Record<FlowEngine, ExpectedRefusal>> = {};
  for (const [engine, refusal] of Object.entries(value)) {
    const known = FLOW_ENGINES.find((candidate) => candidate === engine);
    if (known === undefined || !isExpectedRefusal(refusal))
      throw new TypeError(
        `flow step ${index}: expectedRefusals.${engine} needs a known engine, a code and a message`,
      );
    refusals[known] = { code: refusal.code, message: refusal.message };
  }
  return refusals;
};

const parseStep = (value: unknown, index: number): FlowStep => {
  if (
    !isRecord(value) ||
    typeof value["action"] !== "string" ||
    !ACTIONS.has(value["action"])
  ) {
    throw new TypeError(
      `flow step ${index}: unknown action ${JSON.stringify(value)}`,
    );
  }
  const seed = value["seed"];
  if (!isUint32(seed)) {
    throw new TypeError(
      `flow step ${index}: seed must be an unsigned 32-bit integer`,
    );
  }
  const action = value["action"] as Action;
  const atomic = value["atomic"];
  if (
    atomic !== undefined &&
    (typeof atomic !== "boolean" ||
      (action !== "core batch" && action !== "story batch"))
  ) {
    throw new TypeError(
      `flow step ${index}: atomic needs a core or story batch and a boolean`,
    );
  }
  const operationTypes = value["operationTypes"];
  if (
    operationTypes !== undefined &&
    (action !== "suggest_changes" ||
      !Array.isArray(operationTypes) ||
      operationTypes.length === 0 ||
      !operationTypes.every(
        (type): type is string => typeof type === "string" && type.length > 0,
      ) ||
      new Set(operationTypes).size !== operationTypes.length)
  )
    throw new TypeError(
      `flow step ${index}: operationTypes needs suggest_changes and distinct operation names`,
    );
  const expectedApplied = value["expectedApplied"];
  if (
    expectedApplied !== undefined &&
    (action !== "suggest_changes" ||
      typeof expectedApplied !== "number" ||
      !Number.isSafeInteger(expectedApplied) ||
      expectedApplied < 1)
  )
    throw new TypeError(
      `flow step ${index}: expectedApplied needs suggest_changes and a positive integer`,
    );
  const operations = value["operations"];
  const rawFidelityRefusal = value["expectedFidelityRefusal"];
  const expectedFidelityRefusal = FIDELITY_REFUSALS.find(
    (kind) => kind === rawFidelityRefusal,
  );
  if (
    rawFidelityRefusal !== undefined &&
    (expectedFidelityRefusal === undefined ||
      expectedApplied !== undefined ||
      !BATCH_ACTIONS.has(action) ||
      !Array.isArray(operations) ||
      operations.length === 0)
  )
    throw new TypeError(
      `flow step ${index}: expectedFidelityRefusal needs a pinned batch and a fidelity refusal`,
    );
  const expectedRefusals = parseExpectedRefusals(
    value["expectedRefusals"],
    index,
  );
  if (
    expectedRefusals !== undefined &&
    (expectedApplied !== undefined ||
      expectedFidelityRefusal !== undefined ||
      !BATCH_ACTIONS.has(action) ||
      !Array.isArray(operations) ||
      operations.length === 0)
  )
    throw new TypeError(
      `flow step ${index}: expectedRefusals needs a pinned batch and no other expected outcome`,
    );
  const batchOptions = {
    ...(expectedRefusals === undefined ? {} : { expectedRefusals }),
    ...(expectedFidelityRefusal === undefined
      ? {}
      : { expectedFidelityRefusal }),
    ...(atomic === undefined ? {} : { atomic }),
    ...(operationTypes === undefined ? {} : { operationTypes }),
    ...(expectedApplied === undefined ? {} : { expectedApplied }),
  };
  if (operations === undefined) return { action, seed, ...batchOptions };
  if (
    !BATCH_ACTIONS.has(action) ||
    !Array.isArray(operations) ||
    !operations.every(
      (operation) =>
        isRecord(operation) && typeof operation["type"] === "string",
    )
  ) {
    throw new TypeError(
      `flow step ${index}: operations need a batch step and a type each`,
    );
  }
  return {
    action,
    seed,
    operations: operations as Record<string, unknown>[],
    ...batchOptions,
  };
};

/** Read a flow file; throws a TypeError naming what is wrong. */
export const parseFlowFile = (value: unknown): FlowFile => {
  if (!isRecord(value) || value["version"] !== 1) {
    throw new TypeError("flow file: expected version 1");
  }
  const {
    kind,
    generation,
    fixture,
    mode,
    seed,
    steps,
    origin,
    title,
    swarm,
    weights,
    fixtureSpec: rawSpec,
    fixtureDigest,
  } = value;
  if (!(FLOW_KINDS as readonly unknown[]).includes(kind)) {
    throw new TypeError(`flow file: unknown kind ${JSON.stringify(kind)}`);
  }
  if (!(GENERATIONS as readonly unknown[]).includes(generation)) {
    throw new TypeError(
      `flow file: unknown generation ${JSON.stringify(generation)}`,
    );
  }
  if (typeof fixture !== "string" || typeof mode !== "string") {
    throw new TypeError("flow file: fixture and mode must be strings");
  }
  if (typeof seed !== "number" || !Number.isSafeInteger(seed)) {
    throw new TypeError("flow file: seed must be an integer");
  }
  if (!Array.isArray(steps) || steps.length === 0) {
    throw new TypeError("flow file: expected at least one step");
  }
  if (
    swarm !== undefined &&
    (!Array.isArray(swarm) ||
      swarm.length === 0 ||
      !swarm.every(
        (type): type is string => typeof type === "string" && type.length > 0,
      ) ||
      new Set(swarm).size !== swarm.length)
  ) {
    throw new TypeError(
      "flow file: swarm must be a nonempty list of distinct operation kinds",
    );
  }
  if ((rawSpec !== undefined) !== (generation === "grammar")) {
    throw new TypeError(
      "flow file: a grammar flow, and only one, stores its fixtureSpec",
    );
  }
  const fixtureSpec =
    rawSpec === undefined ? undefined : parseFixtureSpec(rawSpec);
  if (fixtureSpec !== undefined) {
    if (fixture !== GRAMMAR_FIXTURE)
      throw new TypeError(
        `flow file: a fixtureSpec needs fixture ${GRAMMAR_FIXTURE}`,
      );
    const digest = fixtureSpecDigest(fixtureSpec);
    if (fixtureDigest !== digest)
      throw new TypeError(
        `flow file: fixtureDigest ${JSON.stringify(fixtureDigest)} does not match its fixtureSpec (${digest})`,
      );
  }
  return {
    version: 1,
    kind: kind as FlowKind,
    generation: generation as Generation,
    fixture,
    mode,
    seed,
    steps: steps.map(parseStep),
    ...(swarm === undefined ? {} : { swarm }),
    ...(weights === undefined
      ? {}
      : { weights: parseFeatureCoverage(weights) }),
    ...(typeof origin === "string" ? { origin } : {}),
    ...(typeof title === "string" ? { title } : {}),
    ...(fixtureSpec === undefined
      ? {}
      : { fixtureSpec, fixtureDigest: fixtureSpecDigest(fixtureSpec) }),
  };
};

/** Short, stable id of what a flow does (not where it came from). */
export const flowId = (flow: FlowFile): string =>
  createHash("sha256")
    .update(
      JSON.stringify([
        flow.kind,
        flow.generation,
        flow.fixture,
        flow.mode,
        flow.seed,
        flow.steps,
        ...(flow.swarm === undefined ? [] : [flow.swarm]),
        ...(flow.weights === undefined ? [] : [flow.weights]),
        ...(flow.fixtureSpec === undefined
          ? []
          : [fixtureSpecDigest(flow.fixtureSpec)]),
      ]),
    )
    .digest("hex")
    .slice(0, 16);

/**
 * The operations a flow applies, step by step: a batch step's operation
 * types, any other step's action; ids, text and positions left out. Part of
 * a shrunk failure's fingerprint (support/failure-fingerprints.ts).
 */
export const flowShape = (flow: FlowFile): string =>
  flow.steps
    .map((step) =>
      step.operations === undefined || step.operations.length === 0
        ? step.action
        : [
            ...new Set(
              step.operations.map((operation) => String(operation["type"])),
            ),
          ]
            .sort()
            .join("+"),
    )
    .join(" > ");

/** A single-line JSON of `flow`, for an environment variable. */
export const compactFlow = (flow: FlowFile): string => JSON.stringify(flow);
