import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Paragraph, TrackedRunChange } from "../../types/document";
import { dropUnusableResolutionJoins } from "../documentOps";

type Carrier = { id: number; blockers: number[] };

const story = (carriers: readonly Carrier[]): Paragraph[] => [
  {
    type: "paragraph",
    content: carriers.map(({ id, blockers }): TrackedRunChange => ({
      type: "insertion",
      info: { id, author: "A" },
      content: [{ type: "run", content: [{ type: "text", text: "x" }] }],
      resolutionJoins: {
        before: 0,
        after: 0,
        remove: 0,
        deferredRemove: [{ depth: 0, blockers }],
      },
    })),
  },
];

const keptIn = (paragraphs: readonly Paragraph[]): boolean[] =>
  paragraphs.flatMap(({ content }) =>
    content.map(
      (node) => node.type === "insertion" && node.resolutionJoins !== undefined,
    ),
  );

/** Which carriers stay, dropping round by round until nothing changes. */
const keptRoundByRound = (
  carriers: readonly Carrier[],
  kept = carriers.map(() => true),
): boolean[] => {
  const held = new Set(
    carriers.filter((_, index) => kept[index] === true).map(({ id }) => id),
  );
  const next = carriers.map(
    ({ blockers }, index) =>
      kept[index] === true && blockers.every((id) => held.has(id)),
  );
  return next.every((value, index) => value === kept[index])
    ? kept
    : keptRoundByRound(carriers, next);
};

test(
  "joins naming a seam nobody holds go, with every join that then names them",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(
          fc
            .tuple(
              fc.integer({ min: 1, max: 9 }),
              fc.uniqueArray(fc.integer({ min: 1, max: 10 }), { maxLength: 2 }),
            )
            // A seam always names the change that holds it.
            .map(([id, others]): Carrier => ({
              id,
              blockers: [...new Set([id, ...others])],
            })),
          { maxLength: 12 },
        ),
        (carriers) => {
          const paragraphs = story(carriers);
          const expected = keptRoundByRound(carriers);
          const dropped = dropUnusableResolutionJoins(paragraphs);
          expect(keptIn(paragraphs)).toEqual(expected);
          expect(dropped).toBe(expected.filter((kept) => !kept).length);
        },
      ),
      {
        numRuns: 200,
        id: "joins naming a seam nobody holds go, with every join that then names them",
      },
    );
  },
  propertyTestTimeout(10_000),
);

test("a long chain of joins, each naming the next, is dropped in one pass", () => {
  const length = 50_000;
  const paragraphs = story(
    Array.from({ length }, (_, index) => ({
      id: index + 1,
      blockers: [index + 1, index + 2],
    })),
  );
  expect(dropUnusableResolutionJoins(paragraphs)).toBe(length);
});
