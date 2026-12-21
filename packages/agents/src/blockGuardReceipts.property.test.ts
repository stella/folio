/**
 * An agent's read of a paragraph is its content hash. A call that removes
 * or rewrites a block names that hash and lands only while the block still
 * has it; a result lists every hash the call made stale, so the hashes the
 * agent holds, updated from that list, are always the document's. A version
 * pinned for the whole read replaces the per-block hashes only where the
 * surface can compare it with the live version.
 */
import { expect, test } from "bun:test";
import fc from "fast-check";

import { fromMarkdown } from "@stll/folio-core/markdown";
import {
  createDocx,
  FolioDocxReviewer,
  parseFolioDocumentOperationBatch,
} from "@stll/folio-core/server";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../test/property-testing";
import type { FolioAgentBridge } from "./bridge";
import { createReviewerBridge } from "./bridges/reviewer";
import { executeFolioToolCallUntyped } from "./execute";
import type { FolioAgentApplyOperationsSummary } from "./types";

const MARKDOWN = [
  "Alpha opens the agreement.",
  "Beta sets the price.",
  "Gamma fixes the dates.",
  "Delta names the parties.",
  "Epsilon closes it.",
].join("\n\n");

const EDITS = [
  "replaceBlock",
  "deleteBlock",
  "mergeBlockWithNext",
  "replaceInBlock",
  "insertAfterBlock",
] as const;

/** Which hash the call names: the one the agent keeps current, or its first read. */
const READS = ["held", "first"] as const;

type Call = {
  edit: (typeof EDITS)[number];
  target: number;
  read: (typeof READS)[number];
};

const CALLS = fc.array(
  fc.record({
    edit: fc.constantFrom(...EDITS),
    target: fc.nat(8),
    read: fc.constantFrom(...READS),
  }),
  { minLength: 1, maxLength: 6 },
);

const hashesOf = (bridge: FolioAgentBridge): Map<string, string> =>
  new Map(
    Object.values(bridge.snapshot().anchors).map(({ id, contentHash }) => [
      id,
      contentHash,
    ]),
  );

const suggest = (
  bridge: FolioAgentBridge,
  args: Record<string, unknown>,
  options = {},
) => executeFolioToolCallUntyped("suggest_changes", args, bridge, options);

const summaryOf = (
  outcome: ReturnType<typeof executeFolioToolCallUntyped>,
): FolioAgentApplyOperationsSummary => {
  if (!outcome.ok) throw new Error(outcome.error);
  // SAFETY: suggest_changes resolves to an apply summary whenever it succeeds.
  return outcome.result as FolioAgentApplyOperationsSummary;
};

const operationFor = (
  { edit, target }: Call,
  block: { id: string; text: string },
  blockContentHash: string,
): Record<string, unknown> => {
  const precondition = { blockContentHash };
  switch (edit) {
    case "replaceBlock":
      return {
        type: edit,
        blockId: block.id,
        text: `Rewritten ${target}.`,
        precondition,
      };
    case "deleteBlock":
    case "mergeBlockWithNext":
      return { type: edit, blockId: block.id, precondition };
    case "replaceInBlock":
      return {
        type: edit,
        blockId: block.id,
        find: block.text,
        replace: `Edited ${target}.`,
        precondition,
      };
    case "insertAfterBlock":
      return { type: edit, blockId: block.id, text: `Added ${target}.` };
    default:
      edit satisfies never;
      throw new Error("Unhandled edit");
  }
};

const openBridge = async (
  mode: "direct" | "tracked-changes",
  getDocumentVersion?: () => string,
) => {
  const reviewer = await FolioDocxReviewer.fromBuffer(
    await createDocx(fromMarkdown(MARKDOWN)),
    { author: "Agent" },
  );
  return createReviewerBridge(reviewer, {
    mode,
    ...(getDocumentVersion !== undefined && { getDocumentVersion }),
  });
};

test(
  "a guarded call lands only on the block it read, and each result keeps the held hashes current",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom("direct" as const, "tracked-changes" as const),
        CALLS,
        async (mode, calls) => {
          const bridge = await openBridge(mode);
          const first = hashesOf(bridge);
          const held = new Map(first);
          for (const call of calls) {
            const blocks = bridge.snapshot().blocks;
            const block = blocks.at(call.target % blocks.length);
            if (block === undefined) return;
            const live = hashesOf(bridge);
            const named =
              (call.read === "first" ? first.get(block.id) : undefined) ??
              held.get(block.id);
            if (named === undefined)
              throw new Error(`The agent holds no hash for ${block.id}.`);
            const summary = summaryOf(
              suggest(bridge, {
                operations: [operationFor(call, block, named)],
              }),
            );
            expect(summary.read).toBe("blocks");
            const stale =
              call.edit !== "insertAfterBlock" && named !== live.get(block.id);
            if (stale) {
              // Refused, if not for the stale read then for an earlier reason.
              expect(summary.applied).toEqual([]);
              expect(summary.paragraphs).toEqual([]);
              expect(hashesOf(bridge)).toEqual(live);
            } else {
              expect(summary.issues.map(({ code }) => code)).not.toContain(
                "preconditionFailed",
              );
            }
            for (const { blockId, blockContentHash } of summary.paragraphs)
              held.set(blockId, blockContentHash);
            for (const [id, hash] of hashesOf(bridge))
              expect(held.get(id), id).toBe(hash);
          }
        },
      ),
      { id: "block guard receipts keep held hashes current", numRuns: 40 },
    );
  },
  propertyTestTimeout(60_000),
);

/** How the surface answers for the pinned version: no version, another one, or the pinned one. */
const SURFACES = ["unversioned", "moved", "current"] as const;

/** Who hands the bridge the pinned batch: the tool executor, or a host calling the bridge itself. */
const CALLERS = ["executor", "direct"] as const;

const PINNED = "v1";

/** The outcome of one pinned call, whoever made it. */
type PinnedOutcome = {
  applied: readonly { id: string }[];
  codes: readonly string[];
  paragraphs: readonly { blockId: string }[];
};

const pinnedCall = (
  caller: (typeof CALLERS)[number],
  bridge: FolioAgentBridge,
  operation: Record<string, unknown> & { type: "deleteBlock" | "replaceBlock" },
): PinnedOutcome | "refused" => {
  switch (caller) {
    case "executor": {
      const outcome = suggest(
        bridge,
        { documentVersion: PINNED, operations: [operation] },
        { suggestChanges: { documentVersion: { current: PINNED } } },
      );
      if (!outcome.ok) return "refused";
      const summary = summaryOf(outcome);
      expect(summary.read).toBe("document");
      return {
        applied: summary.applied,
        codes: summary.issues.map(({ code }) => code),
        paragraphs: summary.paragraphs,
      };
    }
    case "direct": {
      const result = bridge.applyDocumentOperations({
        read: "document",
        version: PINNED,
        batch: parseFolioDocumentOperationBatch({
          version: 1,
          precondition: { documentVersion: PINNED },
          operations: [{ id: "pinned", ...operation }],
        }),
      });
      return {
        applied: result.applied,
        codes: result.issues.map(({ code }) => code),
        paragraphs: result.paragraphs,
      };
    }
    default:
      caller satisfies never;
      throw new Error("Unhandled caller");
  }
};

test(
  "a pinned version proves the read only where the surface compares it",
  async () => {
    await assertProperty(
      fc.asyncProperty(
        fc.constantFrom(...SURFACES),
        fc.constantFrom(...CALLERS),
        fc.constantFrom("deleteBlock" as const, "replaceBlock" as const),
        fc.nat(4),
        async (surface, caller, edit, target) => {
          const bridge = await openBridge(
            "tracked-changes",
            surface === "unversioned"
              ? undefined
              : () => (surface === "current" ? PINNED : "v2"),
          );
          const before = hashesOf(bridge);
          const block = bridge.snapshot().blocks.at(target);
          if (block === undefined) throw new Error("The fixture has five.");
          const outcome = pinnedCall(
            caller,
            bridge,
            edit === "deleteBlock"
              ? { type: edit, blockId: block.id }
              : { type: edit, blockId: block.id, text: "Pinned." },
          );
          if (surface === "current") {
            if (outcome === "refused")
              throw new Error("A current pin applies.");
            expect(outcome.applied).toHaveLength(1);
            expect(outcome.paragraphs.map(({ blockId }) => blockId)).toContain(
              block.id,
            );
            return;
          }
          // The executor refuses a surface with no version before it parses;
          // every other refusal skips the whole batch.
          if (outcome !== "refused") {
            expect(outcome.applied).toEqual([]);
            expect(outcome.codes).toEqual(["documentVersionMismatch"]);
            expect(outcome.paragraphs).toEqual([]);
          } else {
            expect([caller, surface]).toEqual(["executor", "unversioned"]);
          }
          expect(hashesOf(bridge)).toEqual(before);
        },
      ),
      { id: "pinned version replaces block hashes only when compared" },
    );
  },
  propertyTestTimeout(30_000),
);

test("a built-in bridge checks the read of a caller its types do not reach", async () => {
  const bridge = await openBridge("tracked-changes");
  const before = hashesOf(bridge);
  const block = bridge.snapshot().blocks.at(0);
  if (block === undefined) throw new Error("The fixture has five.");
  const batch = parseFolioDocumentOperationBatch({
    version: 1,
    operations: [{ id: "unread", type: "deleteBlock", blockId: block.id }],
  });
  // Plain JavaScript, or JSON from a host, reaches the bridge untyped.
  const untyped = (proof: unknown) =>
    Reflect.apply(bridge.applyDocumentOperations, bridge, [proof]);
  expect(untyped({ read: "document", batch })).toMatchObject({
    status: "rejected",
    applied: [],
    skipped: [{ id: "unread", reason: "documentVersionMismatch" }],
    paragraphs: [],
  });
  expect(() => untyped({ read: "blocks", batch })).toThrow(
    "required on deleteBlock",
  );
  expect(hashesOf(bridge)).toEqual(before);
});
