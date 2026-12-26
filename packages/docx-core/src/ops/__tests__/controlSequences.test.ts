import { describe, expect, test } from "bun:test";

import { numRunsFactor } from "../../../../../test/property-run-factor";
import { propertyTestTimeout } from "../../../../../test/property-testing";
import type { Document } from "../../model/document";
import { withJoins } from "../keptJoins";
import {
  asParagraphContent,
  childNodes,
  type InlineNode,
  rebuildNode,
} from "../leaves";
import { isAddedRevision } from "../review";
import { checkSequences, type SequenceFault } from "./controlSequences";

/**
 * The faults each length still has, by check and cause. The numbers may only
 * go down: a change that lowers one lowers it here too, and none is added.
 */
const KNOWN_FAULTS: { [Length in 2 | 3]: Readonly<Record<string, number>> } = {
  2: {},
  // Accepting: where a control is closed again, or stands emptied by a pending
  // deletion, tracked typing goes into it, and direct typing stands beside it.
  3: {
    "accept at once: other id": 6,
    "accept at once: text in or out of a control": 57,
    "accept at once: two controls joined": 4,
    "accept in order: other id": 6,
    "accept in order: text in or out of a control": 57,
    "accept in order: two controls joined": 4,
    "accept in reverse: other id": 6,
    "accept in reverse: text in or out of a control": 57,
    "accept in reverse: two controls joined": 4,
    "mixed: orders differ": 79,
  },
};

/** The nightly run also takes the 15,625 sequences of three. */
const RUNS_EVERY_LENGTH = numRunsFactor() >= 10;

const faultsOf = (length: 2 | 3): SequenceFault[] => {
  const faults: SequenceFault[] = [];
  expect(checkSequences(length, (fault) => faults.push(fault))).toBe(
    25 ** length,
  );
  return faults;
};

const countsOf = (faults: readonly SequenceFault[]): Record<string, number> => {
  const counts: Record<string, number> = {};
  for (const { check, cause } of faults) {
    const key = `${check}: ${cause}`;
    counts[key] = (counts[key] ?? 0) + 1;
  }
  return counts;
};

describe("every sequence of edits on two controls alike but for their id", () => {
  test(
    "two edits: only the known faults",
    () => {
      expect(countsOf(faultsOf(2))).toEqual(KNOWN_FAULTS[2]);
    },
    propertyTestTimeout(60_000),
  );

  test.if(RUNS_EVERY_LENGTH)(
    "three edits: only the known faults",
    () => {
      expect(countsOf(faultsOf(3))).toEqual(KNOWN_FAULTS[3]);
    },
    propertyTestTimeout(120_000),
  );

  /** `document` with each cut an insertion records made `deep` instead. */
  const withCuts = (
    document: Document,
    deep: (depth: number) => number,
  ): Document => {
    const recut = (node: InlineNode): InlineNode => {
      const children = childNodes(node);
      const inner =
        children === undefined || node.type === "run"
          ? node
          : rebuildNode(node, children.map(recut));
      return isAddedRevision(inner) && inner.resolutionJoins !== undefined
        ? withJoins(inner, { remove: deep(inner.resolutionJoins.remove) })
        : inner;
    };
    return {
      ...document,
      package: {
        ...document.package,
        document: {
          ...document.package.document,
          content: document.package.document.content.map((block) =>
            block.type === "paragraph"
              ? {
                  ...block,
                  content: asParagraphContent(block.content.map(recut)),
                }
              : block,
          ),
        },
      },
    };
  };

  // Two edits have no known fault, so the first one found is a new one.
  test.each([
    { name: "no cut", deep: () => 0 },
    {
      name: "a cut too shallow",
      deep: (depth: number) => Math.max(0, depth - 1),
    },
    { name: "a cut too deep", deep: (depth: number) => depth + 1 },
  ])(
    "notices insertions that record $name",
    ({ deep }) => {
      const found = new Error("A fault the table does not know.");
      expect(() =>
        checkSequences(
          2,
          () => {
            throw found;
          },
          (tracked) => withCuts(tracked, deep),
        ),
      ).toThrow(found);
    },
    propertyTestTimeout(60_000),
  );
});
