/**
 * Small batches of paragraph operations against the same operations as
 * single calls (`replayInListedOrder`, the batch contract replayed without
 * either engine). Each case compares, for every prefix of two or more
 * operations, each operation's outcome and the document it leaves.
 *
 * Every pair runs, and every 97th triple, a fixed sample. A case that still
 * differs is listed in `__fixtures__/batchContractReplay.baseline.json` with
 * exactly the differences it shows. The list only shrinks: a listed case that
 * differs otherwise, or no longer differs, fails until its entry is changed
 * by hand to what remains.
 */
import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import path from "node:path";

import {
  replayInListedOrder,
  type ReplayOutcome,
  type ReplayTarget,
} from "../../../../test/consumer-scenarios/support/contract-replay";
import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioDocumentOperation,
  type FolioDocumentOperationMode,
} from "../document-operations";
import { createDocx } from "../docx/rezip";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { FolioDocxReviewer } from "./headless";

const TEXTS = [
  "Alpha one",
  "Beta two",
  "Gamma three",
  "Delta four",
  "Closing words.",
] as const;
const IDS = [
  "412DDC7F",
  "3CEFFC83",
  "31617F9A",
  "5E88C024",
  "6A0C1D2E",
] as const;
const SNAPSHOT_IDS: ReadonlySet<string> = new Set(IDS);
const LAST = TEXTS.length - 1;

const MODES = [
  "direct",
  "tracked-changes",
] as const satisfies readonly FolioDocumentOperationMode[];
type Mode = (typeof MODES)[number];

/** The kinds triples combine; pairs add a comment, which reshapes nothing. */
const TRIPLE_KINDS = [
  "mergeBlockWithNext",
  "deleteBlock",
  "splitBlock",
  "insertBeforeBlock",
  "insertAfterBlock",
  "setBlockParagraphProperties",
] as const;
const PAIR_KINDS = [...TRIPLE_KINDS, "commentOnBlock"] as const;
type Kind = (typeof PAIR_KINDS)[number];

type Generated = { kind: Kind; block: number };
type Case = { mode: Mode; operations: readonly Generated[] };

const generatedOver = (kinds: readonly Kind[]): readonly Generated[] =>
  kinds.flatMap((kind) =>
    TEXTS.flatMap((_, block) =>
      kind === "mergeBlockWithNext" && block === LAST ? [] : [{ kind, block }],
    ),
  );
const TRIPLE_OPERATIONS = generatedOver(TRIPLE_KINDS);
const PAIR_OPERATIONS = generatedOver(PAIR_KINDS);

const PAIRS: readonly Case[] = MODES.flatMap((mode) =>
  PAIR_OPERATIONS.flatMap((first) =>
    PAIR_OPERATIONS.map((second) => ({ mode, operations: [first, second] })),
  ),
);
/** Every 97th triple: a stride prime to the kind and paragraph counts, so the sample spreads over both. */
const TRIPLE_STRIDE = 97;
const TRIPLES: readonly Case[] = MODES.flatMap((mode) =>
  TRIPLE_OPERATIONS.flatMap((first) =>
    TRIPLE_OPERATIONS.flatMap((second) =>
      TRIPLE_OPERATIONS.map((third) => ({
        mode,
        operations: [first, second, third],
      })),
    ),
  ),
).filter((_, index) => index % TRIPLE_STRIDE === 0);

const idAt = (index: number): string =>
  IDS[index] ?? panic("Expected a paragraph id", { index });

/** The id of a case, as the baseline lists it. */
const caseId = ({ mode, operations }: Case): string =>
  [
    mode,
    ...operations.map(({ kind, block }) => `${kind}:${String(block)}`),
  ].join(" ");

const operationOf = (
  { kind, block }: Generated,
  index: number,
): FolioDocumentOperation => {
  const id = `op${String(index)}`;
  const blockId = idAt(block);
  switch (kind) {
    case "mergeBlockWithNext":
      return { id, type: kind, blockId, separator: " " };
    case "deleteBlock":
      return { id, type: kind, blockId };
    case "splitBlock":
      return { id, type: kind, blockId, offset: 3 };
    case "insertBeforeBlock":
    case "insertAfterBlock":
      return { id, type: kind, blockId, text: `Put ${String(index)}` };
    case "setBlockParagraphProperties":
      return { id, type: kind, blockId, properties: { alignment: "center" } };
    case "commentOnBlock":
      return { id, type: kind, blockId, comment: { text: "note" } };
    default:
      kind satisfies never;
      return panic("Unknown generated kind", { kind });
  }
};

let source: ArrayBuffer | undefined;
const open = async (): Promise<FolioDocxReviewer> => {
  if (source === undefined) {
    const document = fromMarkdown(TEXTS.join("\n\n"));
    for (const [index, block] of document.package.document.content.entries()) {
      if (block.type !== "paragraph")
        return panic("Expected paragraphs only", { index });
      block.paraId = idAt(index);
    }
    source = await createDocx(document);
  }
  return FolioDocxReviewer.fromBuffer(source, {
    author: "Reviewer",
    session: "canonical",
  });
};

/** An id as cases compare it: a snapshot id itself, any id allocated since as `new`. */
const comparable = (id: string): string => (SNAPSHOT_IDS.has(id) ? id : "new");

/**
 * What the document reads as: each paragraph's id, words, alignment and
 * deleted mark, and how many comments it holds. Allocated ids compare by
 * place, not by number.
 */
const readingOf = (reviewer: FolioDocxReviewer): string => {
  const deleted = new Set(
    reviewer
      .getChanges({ type: "paragraphMarkDeleted" })
      .map(({ blockId }) => blockId),
  );
  const blocks = reviewer
    .getContent()
    .map((block) =>
      block.kind === "diagnostic"
        ? panic("Expected paragraphs only", { id: block.id })
        : [
            comparable(block.id),
            block.text,
            String(block.directAlignment),
            deleted.has(block.id) ? "deleted" : "",
          ].join("|"),
    );
  return JSON.stringify({ blocks, comments: reviewer.getComments().length });
};

const outcomeText = (outcome: ReplayOutcome): string => {
  if (outcome.status === "skipped") return `skipped ${outcome.reason}`;
  const identity = outcome.paragraphIdentity;
  if (identity === undefined) return "applied";
  switch (identity.type) {
    case "joined":
    case "deletedFinalHoldsPrevious":
      return `applied ${identity.type} ${comparable(identity.blockId)} ${comparable(identity.retiredBlockId)}`;
    case "retained":
      return `applied retained ${comparable(identity.blockId)}`;
    default:
      identity satisfies never;
      return panic("Unknown paragraph identity");
  }
};

type Run = { outcomes: string[]; reading: string };

const batchRun = async (
  mode: Mode,
  operations: readonly FolioDocumentOperation[],
): Promise<Run> => {
  const reviewer = await open();
  const result = reviewer.applyDocumentOperations(
    { version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION, mode, operations },
    { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
  );
  const outcomes = operations.map(({ id }): ReplayOutcome => {
    const applied = result.applied.find((entry) => entry.id === id);
    const skipped = result.skipped.find((entry) => entry.id === id);
    if (applied !== undefined)
      return applied.paragraphIdentity === undefined
        ? { id, status: "applied" }
        : {
            id,
            status: "applied",
            paragraphIdentity: applied.paragraphIdentity,
          };
    if (skipped !== undefined)
      return { id, status: "skipped", reason: skipped.reason };
    return panic("A batch neither applied nor skipped an operation", { id });
  });
  return { outcomes: outcomes.map(outcomeText), reading: readingOf(reviewer) };
};

/** A short, stable digest of two readings that differ. */
const digestOf = (batch: string, replay: string): string =>
  createHash("sha256").update(`${batch}\n${replay}`).digest("hex").slice(0, 12);

/**
 * How a case's batches differ from its replay: for each prefix length, each
 * operation whose outcome differs, with both outcomes, and the document where
 * it differs, with a digest of both readings. A listed case that comes to
 * differ in any other way no longer matches its entry.
 */
const differencesOf = async ({
  mode,
  operations: generated,
}: Case): Promise<string[]> => {
  const operations = generated.map(operationOf);
  const replayed = await open();
  const target: ReplayTarget = replayed;
  const replay = replayInListedOrder({
    target,
    operations,
    mode,
    read: () => readingOf(replayed),
  });
  const differences: string[] = [];
  // A one-operation batch is a single call: prefixes start at two.
  for (let length = 2; length <= operations.length; length += 1) {
    const batch = await batchRun(mode, operations.slice(0, length));
    for (const [index, outcome] of batch.outcomes.entries()) {
      const single = replay.outcomes[index];
      const alone = single === undefined ? "missing" : outcomeText(single);
      if (alone !== outcome)
        differences.push(
          `${String(length)} op${String(index)}: batch ${outcome}; replay ${alone}`,
        );
    }
    const reading = replay.readings[length - 1] ?? "missing";
    if (reading !== batch.reading)
      differences.push(
        `${String(length)} document ${digestOf(batch.reading, reading)}`,
      );
  }
  return differences;
};

const GENERATED: ReadonlySet<string> = new Set(
  [...PAIRS, ...TRIPLES].map(caseId),
);

const BASELINE_PATH = path.join(
  import.meta.dir,
  "__fixtures__/batchContractReplay.baseline.json",
);

/** The listed cases, each with the differences it still shows. */
const readBaseline = (): ReadonlyMap<string, readonly string[]> => {
  const parsed: unknown = JSON.parse(readFileSync(BASELINE_PATH, "utf8"));
  if (typeof parsed !== "object" || parsed === null || Array.isArray(parsed))
    return panic("The baseline is no object of cases", { path: BASELINE_PATH });
  const listed = new Map<string, readonly string[]>();
  for (const [id, differences] of Object.entries(parsed)) {
    if (
      !Array.isArray(differences) ||
      differences.length === 0 ||
      !differences.every((entry) => typeof entry === "string")
    )
      return panic("A baseline case lists no differences", { id });
    if (!GENERATED.has(id))
      return panic("A baseline case is no generated case", { id });
    listed.set(
      id,
      differences.filter((entry) => typeof entry === "string"),
    );
  }
  return listed;
};
const baseline = readBaseline();

/** How `generated` departs from the baseline, or null where it matches its entry. */
const departureOf = async (generated: Case): Promise<string | null> => {
  const id = caseId(generated);
  const differences = await differencesOf(generated);
  const listed = baseline.get(id) ?? [];
  return JSON.stringify(differences) === JSON.stringify(listed)
    ? null
    : `${JSON.stringify(id)}: ${JSON.stringify(differences)} (listed ${JSON.stringify(listed)})`;
};

/** Every case of `cases` that departs from the baseline. */
const departuresOf = async (cases: readonly Case[]): Promise<string[]> => {
  const departures: string[] = [];
  for (const generated of cases) {
    const departure = await departureOf(generated);
    if (departure !== null) departures.push(departure);
  }
  return departures;
};

describe("a batch against the same operations as single calls", () => {
  test("every pair matches the replay, or differs exactly as the baseline lists", async () => {
    expect(await departuresOf(PAIRS)).toEqual([]);
  }, 300_000);

  test("every sampled triple matches the replay, or differs exactly as the baseline lists", async () => {
    expect(await departuresOf(TRIPLES)).toEqual([]);
  }, 300_000);
});
