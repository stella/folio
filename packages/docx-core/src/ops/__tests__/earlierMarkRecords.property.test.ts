/**
 * The tracked changes a paragraph mark's formatting change records from
 * before it: one of the kind the mark states is that change stated again,
 * any other is the mark's own once the formatting change is rejected.
 */
import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import {
  type Document,
  type Paragraph,
  paragraphMarkOf,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { contractViolation } from "../contract";
import { identityKeysIn } from "../ids";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

setDefaultTimeout(propertyTestTimeout(60_000));

const info = (id: number) => ({
  id,
  author: "Reviewer",
  date: "2026-01-01T00:00:00Z",
});
const KINDS = ["ins", "moveTo", "del", "moveFrom"] as const;
type Kind = (typeof KINDS)[number];

const paragraphShapes = fc.record({
  added: fc.subarray(["ins", "moveTo"] as const),
  removed: fc.subarray(["del", "moveFrom"] as const),
  change: fc.constantFrom("none", "bare", "records"),
  earlier: fc.uniqueArray(fc.constantFrom(...KINDS), {
    minLength: 1,
    maxLength: 2,
  }),
  content: fc.constantFrom("none", "text", "insertion", "deletion"),
});
const shapes = fc.array(paragraphShapes, { minLength: 1, maxLength: 4 });
type Shapes = ArbitraryValue<typeof shapes>;

const markOf = (
  { added, removed }: Shapes[number],
  base: number,
): Pick<Paragraph, "pPrMark"> => {
  const pPrMark = paragraphMarkOf([
    ...added.map((kind, at) => ({ kind, info: info(base + 1 + at * 10) })),
    ...removed.map((kind, at) => ({ kind, info: info(base + 2 + at * 10) })),
  ]);
  return pPrMark === undefined ? {} : { pPrMark };
};

const textRun = (text: string) => ({
  type: "run" as const,
  content: [{ type: "text" as const, text }],
});

/**
 * A paragraph's text, and for a tracked kind a change over a link with a
 * field beside it, which a save writes as several elements.
 */
const paragraphContent = (
  { content }: Shapes[number],
  index: number,
  base: number,
): Paragraph["content"] => {
  switch (content) {
    case "none":
      return [];
    case "text":
      return [textRun(`[${index}]`)];
    case "insertion":
    case "deletion":
      return [
        textRun(`[${index}]`),
        {
          type: content,
          info: info(base + 5),
          content: [
            textRun("before "),
            { type: "hyperlink", anchor: "terms", children: [textRun("link")] },
            textRun(" after "),
            {
              type: "simpleField",
              instruction: " PAGE ",
              fieldType: "PAGE",
              content: [textRun("1")],
            },
          ],
        },
      ];
    default:
      content satisfies never;
      return panic("A paragraph's content kind is one of the drawn ones.");
  }
};

const paragraphOf = (shape: Shapes[number], index: number): Paragraph => {
  const base = (index + 1) * 100;
  return {
    type: "paragraph",
    paraId: (0x1000 + index).toString(16).toUpperCase().padStart(8, "0"),
    content: paragraphContent(shape, index, base),
    ...markOf(shape, base),
    ...(shape.change === "none"
      ? {}
      : {
          formatting: { runProperties: { bold: true } },
          markPropertyChange: {
            type: "paragraphMarkPropertyChange" as const,
            info: info(base + 3),
            previousFormatting: { runProperties: { italic: true } },
            ...(shape.change === "records"
              ? {
                  previousMarkRecords: shape.earlier.map((kind, at) => ({
                    kind,
                    info: info(base + 20 + at),
                  })),
                }
              : {}),
          },
        }),
  };
};

const documentOf = (drawn: Shapes): Document => ({
  package: {
    document: {
      content: [
        ...drawn.map(paragraphOf),
        { type: "paragraph", paraId: "00000001", content: [textRun("[end]")] },
      ],
    },
  },
});

const contentOf = (document: Document) => document.package.document.content;
const revisionIdsOf = (document: Document): number[] =>
  identityKeysIn(contentOf(document)).flatMap((key) => {
    const [space, id] = key.split(":");
    return space === "revision" ? [Number(id)] : [];
  });
/**
 * What a reader lists: the changes over a link, the marks' own records and
 * the formatting changes.
 */
const listedIds = (document: Document): number[] =>
  contentOf(document).flatMap((block) =>
    block.type === "paragraph"
      ? [
          ...block.content.flatMap((item) =>
            item.type === "insertion" || item.type === "deletion"
              ? [item.info.id]
              : [],
          ),
          block.pPrMark?.info.id,
          block.pPrMark?.deletion?.info.id,
          block.markPropertyChange?.info.id,
        ].filter((id) => id !== undefined)
      : [],
  );

/** The resolved document, or `undefined` when the decision is refused. */
const resolve = (
  document: Document,
  revisionIds: readonly number[],
  decision: RevisionDecision,
): Document | undefined => {
  const before = structuredClone(document);
  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision,
  });
  expect(document).toStrictEqual(before);
  if (result.isErr()) return undefined;
  const resolved = result.value.document;
  expect(contractViolation(resolved)).toBeUndefined();
  const ids = revisionIdsOf(resolved);
  expect(new Set(ids).size).toBe(ids.length);
  expect(
    applyDocumentOps(resolved, result.value.inverse).unwrap().document,
  ).toStrictEqual(before);
  return resolved;
};

const decisions = fc.constantFrom(...Object.values(REVISION_DECISIONS));
const orders = fc.array(fc.nat(), { minLength: 40, maxLength: 40 });

/** Decide listed changes one at a time, in the drawn order, until none is left. */
const oneAtATime = (
  document: Document,
  order: readonly number[],
  decision: RevisionDecision,
): Document => {
  let current = document;
  for (const rank of order) {
    const listed = listedIds(current);
    if (listed.length === 0) break;
    const from = rank % listed.length;
    let next: Document | undefined;
    for (const id of [...listed.slice(from), ...listed.slice(0, from)]) {
      next = resolve(current, [id], decision);
      if (next !== undefined) break;
    }
    current = next ?? panic("Some listed change can always be decided.");
  }
  return current;
};

describe("earlier tracked changes in a paragraph mark's formatting change", () => {
  /** `tally` counts the marks restating a record, holding another, or stating one side twice, and the changes over a link. */
  const anyOrderLaw = (tally: {
    restated: number;
    earlier: number;
    twice: number;
    linked: number;
  }) =>
    fc.property(shapes, orders, decisions, (drawn, order, decision) => {
      const document = documentOf(drawn);
      const atOnce =
        resolve(document, revisionIdsOf(document), decision) ??
        panic("Deciding every change is never refused.");
      expect(revisionIdsOf(atOnce)).toEqual([]);
      const stepwise = oneAtATime(document, order, decision);
      expect(revisionIdsOf(stepwise)).toEqual([]);
      expect(stepwise).toStrictEqual(atOnce);
      for (const { added, removed, change, earlier, content } of drawn) {
        if (content === "insertion" || content === "deletion")
          tally.linked += 1;
        if (added.length > 1 || removed.length > 1) tally.twice += 1;
        if (change !== "records") continue;
        const own = new Set<Kind>([...added, ...removed]);
        if (earlier.some((kind) => own.has(kind))) tally.restated += 1;
        if (earlier.some((kind) => !own.has(kind))) tally.earlier += 1;
      }
    });

  test("all at once decides as one at a time, in any order", async () => {
    await assertProperty(
      anyOrderLaw({ restated: 0, earlier: 0, twice: 0, linked: 0 }),
      {
        id: "earlier mark records resolve in any order",
        numRuns: 1_000,
      },
    );
  });

  /** The first mark's changes: its addition, its removal, its formatting. */
  const changesOf = ({ added, removed, earlier }: Shapes[number]) => {
    const addedKinds = new Set<Kind>(added);
    const removedKinds = new Set<Kind>(removed);
    const own = new Set<Kind>([...added, ...removed]);
    const earlierIds = (stated: (kind: Kind) => boolean) =>
      earlier.flatMap((kind, at) => (stated(kind) ? [120 + at] : []));
    return [
      [
        ...added.map((_kind, at) => 101 + at * 10),
        ...earlierIds((kind) => addedKinds.has(kind)),
      ],
      [
        ...removed.map((_kind, at) => 102 + at * 10),
        ...earlierIds((kind) => removedKinds.has(kind)),
      ],
      [103, ...earlierIds((kind) => !own.has(kind))],
    ];
  };
  const resolvePresent = (
    document: Document | undefined,
    ids: readonly number[],
    decision: RevisionDecision,
  ): Document | undefined => {
    if (document === undefined) return undefined;
    const present = new Set(revisionIdsOf(document));
    const left = ids.filter((id) => present.has(id));
    return left.length === 0 ? document : resolve(document, left, decision);
  };

  test("two decisions of one mark give one document in either order", async () => {
    await assertProperty(
      fc.property(
        shapes,
        fc.nat({ max: 2 }),
        decisions,
        decisions,
        ([shape], split, one, other) => {
          if (shape === undefined) return;
          const document = documentOf([shape]);
          const changes = changesOf(shape);
          const part = changes[split] ?? [];
          const rest = changes.filter((ids) => ids !== part).flat();
          const first = resolvePresent(
            resolvePresent(document, part, one),
            rest,
            other,
          );
          const second = resolvePresent(
            resolvePresent(document, rest, other),
            part,
            one,
          );
          // An order can be refused, which leaves the document as it is.
          if (first === undefined || second === undefined) return;
          expect(first).toStrictEqual(second);
        },
      ),
      { id: "two decisions of one mark in either order", numRuns: 1_000 },
    );
  });

  test("the generated marks restate records and hold other earlier ones", async () => {
    const tally = { restated: 0, earlier: 0, twice: 0, linked: 0 };
    await checkCoverageSample(anyOrderLaw(tally), 200);
    expect(tally.restated).toBeGreaterThan(30);
    expect(tally.earlier).toBeGreaterThan(30);
    expect(tally.twice).toBeGreaterThan(30);
    expect(tally.linked).toBeGreaterThan(30);
  });

  test.each([101, 111])(
    "accepting the addition by record %i keeps both records of its removal",
    (id) => {
      const document = documentOf([
        {
          added: ["ins", "moveTo"],
          removed: ["del", "moveFrom"],
          change: "none",
          earlier: ["ins"],
          content: "text",
        },
      ]);
      const accepted = decided(document, id, REVISION_DECISIONS.ACCEPT);
      expect(markIn(accepted)).toStrictEqual({
        kind: "moveFrom",
        info: info(112),
        alsoRecorded: [{ kind: "del", info: info(102) }],
      });
    },
  );

  const CHANGE = 103;
  const EARLIER = 120;
  const one = (own: Kind | undefined, earlier: Kind) => {
    const added = own === "ins" || own === "moveTo" ? [own] : [];
    const removed = own === "del" || own === "moveFrom" ? [own] : [];
    return {
      document: documentOf([
        {
          added,
          removed,
          change: "records",
          earlier: [earlier],
          content: "text",
        },
      ]),
      own: added.length === 0 ? 102 : 101,
    };
  };
  const decided = (
    document: Document,
    id: number,
    decision: RevisionDecision,
  ): Document =>
    resolve(document, [id], decision) ?? panic("The decision is refused.");
  const markIn = (document: Document) => {
    const block = contentOf(document)[0];
    return block?.type === "paragraph" ? block.pPrMark : undefined;
  };

  test.each([...KINDS])(
    "rejecting only the formatting change leaves one %s on the mark",
    (kind) => {
      const { document, own } = one(kind, kind);
      expect(
        revisionIdsOf(decided(document, CHANGE, REVISION_DECISIONS.REJECT)),
      ).toEqual([own]);
    },
  );

  test.each([...KINDS])(
    "rejecting the formatting change brings back an earlier %s, pending",
    (kind) => {
      const { document } = one(undefined, kind);
      const rejected = decided(document, CHANGE, REVISION_DECISIONS.REJECT);
      expect(markIn(rejected)).toStrictEqual({ kind, info: info(EARLIER) });
      expect(listedIds(rejected)).toEqual([EARLIER]);
    },
  );

  test("an earlier insertion comes back beside the deletion of the mark", () => {
    const { document, own } = one("del", "ins");
    expect(
      markIn(decided(document, CHANGE, REVISION_DECISIONS.REJECT)),
    ).toStrictEqual({
      kind: "ins",
      info: info(EARLIER),
      deletion: { info: info(own) },
    });
  });

  test("deciding the mark takes its copy from the pending snapshot", () => {
    const { document, own } = one("del", "del");
    expect(
      revisionIdsOf(decided(document, own, REVISION_DECISIONS.REJECT)),
    ).toEqual([CHANGE]);
  });

  test.each([
    ["ins", "moveTo"],
    ["del", "moveFrom"],
  ] as const)(
    "a mark with a pending %s refuses an earlier %s beside it",
    (own, earlier) => {
      const { document } = one(own, earlier);
      expect(
        resolve(document, [CHANGE], REVISION_DECISIONS.REJECT),
      ).toBeUndefined();
    },
  );
});
