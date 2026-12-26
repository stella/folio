import { expect, setDefaultTimeout, spyOn, test } from "bun:test";
import * as fc from "fast-check";

import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, Paragraph } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { normalizeForOps } from "../contract";
import { formatParaId, identityKeysIn } from "../ids";
import * as leaves from "../leaves";
import * as scope from "../resolutionScope";
import {
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  INHERIT_RUN_PROPS,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";
import {
  opSeedArbitrary,
  reviewDocumentArbitrary,
  trackedOpFor,
} from "./documentArbitraries";

setDefaultTimeout(propertyTestTimeout(60_000));

const decisionArbitrary = fc.constantFrom(
  REVISION_DECISIONS.ACCEPT,
  REVISION_DECISIONS.REJECT,
);

const resolve = (id: number, decision: RevisionDecision): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
  story: OP_STORIES.MAIN,
  revisionIds: [id],
  decision,
});

/** The ids the main story's changes carry, each once. */
const revisionIdsOf = (document: Document): number[] => [
  ...new Set(
    identityKeysIn(document.package.document.content).flatMap((key) => {
      const [, id] = /^revision:(\d+)$/u.exec(key) ?? [];
      return id === undefined ? [] : [Number(id)];
    }),
  ),
];

type Tally = { leftOut: number };

/** Resolving changes one at a time gives what reading every paragraph for each gives. */
const oneAtATimeLaw = (tally: Tally) => {
  const select = scope.paragraphsToResolve;
  const step = (
    document: Document,
    op: DocumentOp,
    everyParagraph: boolean,
  ) => {
    const chosen = spyOn(scope, "paragraphsToResolve");
    chosen.mockImplementation((options) => {
      if (everyParagraph) return options.paragraphs;
      const read = select(options);
      if (read.length < options.paragraphs.length) tally.leftOut += 1;
      return read;
    });
    const applied = applyDocumentOp(document, op);
    chosen.mockRestore();
    if (applied.isErr()) {
      const { reason, message } = applied.error;
      return { status: "refused", reason, message } as const;
    }
    const { document: next, inverse, touched, revisions } = applied.value;
    return { status: "applied", next, inverse, touched, revisions } as const;
  };
  return fc.property(
    reviewDocumentArbitrary,
    fc.array(opSeedArbitrary, { minLength: 1, maxLength: 8 }),
    fc.array(fc.tuple(fc.nat(), decisionArbitrary), {
      minLength: 1,
      maxLength: 12,
    }),
    (document, seeds, picks) => {
      let current = document;
      for (const [index, seed] of seeds.entries()) {
        const applied = applyDocumentOp(
          current,
          trackedOpFor(current, seed, index),
        );
        if (applied.isOk()) current = applied.value.document;
      }
      let whole = current;
      for (const [pick, decision] of picks) {
        const ids = revisionIdsOf(current);
        const id = ids[pick % Math.max(1, ids.length)];
        if (id === undefined) return;
        const op = resolve(id, decision);
        const expected = step(whole, op, true);
        const actual = step(current, op, false);
        expect(actual).toStrictEqual(expected);
        if (actual.status === "refused" || expected.status === "refused")
          continue;
        current = actual.next;
        whole = expected.next;
      }
    },
  );
};

test("resolving changes one at a time gives what reading every paragraph for each gives", async () => {
  await assertProperty(oneAtATimeLaw({ leftOut: 0 }), {
    id: "resolution reads only the paragraphs it can change",
    numRuns: 150,
  });
});

test("the generated resolutions leave paragraphs out", async () => {
  const tally: Tally = { leftOut: 0 };
  await checkCoverageSample(oneAtATimeLaw(tally), 30);
  expect(tally.leftOut).toBeGreaterThan(20);
});

const trackedParagraphs = (count: number): Document => {
  const paraIds = Array.from({ length: count }, (_, index) =>
    formatParaId(0x10000000 + index),
  );
  const document = normalizeForOps({
    package: {
      document: {
        content: paraIds.map((paraId): Paragraph => ({
          type: "paragraph",
          paraId,
          content: [
            { type: "run", content: [{ type: "text", text: "Clause text" }] },
          ],
        })),
      },
    },
  });
  return applyDocumentOps(
    document,
    paraIds.map((blockId, index) => ({
      type: DOCUMENT_OP_TYPES.INSERT_TEXT,
      at: { story: OP_STORIES.MAIN, blockId, offset: 2 },
      text: "x",
      runProps: INHERIT_RUN_PROPS,
      revision: {
        id: index + 1,
        author: "A",
        date: "2026-01-01T00:00:00Z",
      },
    })),
  ).unwrap().document;
};

test.each([REVISION_DECISIONS.ACCEPT, REVISION_DECISIONS.REJECT])(
  "resolving four times as many changes one at a time (%s) reads records in proportion",
  (decision) => {
    const reads = spyOn(leaves, "childNodes");
    const work = (count: number): number => {
      const document = trackedParagraphs(count);
      reads.mockClear();
      applyDocumentOps(
        document,
        Array.from({ length: count }, (_, index) =>
          resolve(index + 1, decision),
        ),
      ).unwrap();
      return reads.mock.calls.length;
    };
    try {
      const small = work(32);
      expect(work(128)).toBeLessThanOrEqual(5 * small);
    } finally {
      reads.mockRestore();
    }
  },
);
