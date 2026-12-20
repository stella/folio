/**
 * A deletion holding only a comment's range markers shows nothing of its
 * own, so it is decided with the deletion holding that comment's reference
 * mark. The records link through the comment they name, whoever made them.
 */
import { expect, test } from "bun:test";

import type {
  Document,
  Paragraph,
  ParagraphContent,
  Run,
} from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { equalForStaleness } from "../equality";
import { applyBatch } from "../sequencing/applyBatch";
import type { DocumentBatch } from "../sequencing/envelope";
import { transformBatch } from "../sequencing/transform";
import {
  DOCUMENT_OP_SCHEMA_VERSION,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "../types";

const run = (text: string): Run => ({
  type: "run",
  content: [{ type: "text", text }],
});
const deletion = (
  id: number,
  author: string,
  content: (Run | ParagraphContent)[],
): ParagraphContent =>
  ({
    type: "deletion",
    info: { id, author, date: "2024-01-01T00:00:00Z" },
    content,
    resolutionJoins: { before: 0, after: 0, remove: 0 },
  }) as ParagraphContent;
/** The same deletion as part of a pending suggestion. */
const suggested = (record: ParagraphContent): ParagraphContent =>
  record.type === "deletion"
    ? { ...record, info: { ...record.info, suggestionId: "s1" } }
    : record;
const start = (id: number) => ({ type: "commentRangeStart", id }) as const;
const end = (id: number) => ({ type: "commentRangeEnd", id }) as const;
const mark = (id: number) => ({ type: "commentReference", id }) as const;

const documentOf = (...contents: ParagraphContent[][]): Document => ({
  package: {
    document: {
      content: contents.map((content, index): Paragraph => ({
        type: "paragraph",
        paraId: `0000000${String(index + 1)}`,
        content,
      })),
      comments: [1, 2]
        .filter((id) =>
          JSON.stringify(contents).includes(`"id":${String(id)}}`),
        )
        .map((id) => ({
          id,
          author: "A",
          date: "2024-01-01T00:00:00Z",
          anchorKind: "range" as const,
          content: [{ type: "paragraph" as const, content: [run("Note")] }],
        })),
    },
  },
});

/** The document as a file states it: a deletion records no joins there. */
const loaded = (document: Document): Document => ({
  package: {
    ...document.package,
    document: {
      ...document.package.document,
      content: document.package.document.content.map((block) =>
        block.type === "paragraph"
          ? {
              ...block,
              content: block.content.map((node): ParagraphContent => {
                if (node.type !== "deletion") return node;
                const { resolutionJoins: _joins, ...record } = node;
                return record;
              }),
            }
          : block,
      ),
    },
  },
});

const resolveOp = (
  revisionIds: number[],
  decision: "accept" | "reject",
): DocumentOp => ({
  type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
  story: OP_STORIES.MAIN,
  revisionIds,
  decision,
});
const decide = (
  document: Document,
  revisionIds: number[],
  decision: "accept" | "reject",
) => applyDocumentOp(document, resolveOp(revisionIds, decision)).unwrap();

const commentIds = (document: Document) =>
  (document.package.document.comments ?? []).map(({ id }) => id);

const batchOf = (opId: string, ops: DocumentOp[]): DocumentBatch => ({
  schema: DOCUMENT_OP_SCHEMA_VERSION,
  opId,
  actor: opId,
  baseRev: 0,
  ops,
});

/** A peer typing in the paragraph holding the markers. */
const typing = (blockId: string): DocumentOp[] => [
  {
    type: DOCUMENT_OP_TYPES.INSERT_TEXT,
    at: { story: OP_STORIES.MAIN, blockId, offset: 3 },
    text: "X",
    runProps: "inherit",
  },
];

/** What a peer decides of the markers' own record meanwhile. */
const MARKER_DECISIONS: Record<string, DocumentOp[]> = {
  "rejecting the markers' deletion": [resolveOp([11], "reject")],
  "accepting the markers' deletion": [resolveOp([11], "accept")],
};

const contents = (document: Document) =>
  document.package.document.content.map((block) =>
    block.type === "paragraph" ? block.content : [],
  );

const TWO_COMMENTS = () =>
  documentOf(
    [
      deletion(10, "A", [start(1), run("One"), mark(1)]),
      deletion(20, "B", [start(2), run("Two"), mark(2)]),
    ],
    [deletion(11, "A", [end(1), end(2)]), run("Next.")],
  );

test("a deletion marking two comments waits while one of their marks is undecided", () => {
  const pending = TWO_COMMENTS();
  for (const id of [10, 20])
    expect(contents(decide(pending, [id], "reject").document).at(1)).toEqual(
      contents(pending).at(1) ?? [],
    );
});

// Each comment keeps or loses its range end by its own decision alone.
for (const first of ["accept", "reject"] as const)
  for (const second of ["accept", "reject"] as const) {
    const steps = [
      { id: 10, decision: first, comment: 1 },
      { id: 20, decision: second, comment: 2 },
    ];
    const kept = steps.filter(({ decision }) => decision === "reject");
    for (const [order, ordered] of Object.entries({
      "first to last": steps,
      "last to first": steps.toReversed(),
    }))
      test(`a deletion marking two comments follows each one's decision: ${first}, ${second}, decided ${order}`, () => {
        let document = TWO_COMMENTS();
        for (const { id, decision } of ordered)
          ({ document } = decide(document, [id], decision));
        expect(contents(document)).toEqual([
          kept.flatMap(({ comment }) => [
            start(comment),
            run(comment === 1 ? "One" : "Two"),
            mark(comment),
          ]),
          [...kept.map(({ comment }) => end(comment)), run("Next.")],
        ]);
        expect(commentIds(document)).toEqual(
          kept.map(({ comment }) => comment),
        );
      });
  }

test("a marker in a wrapper showing nothing is decided with its comment's mark", () => {
  const wrapped = (content: ParagraphContent[]): ParagraphContent => ({
    type: "inlineWrapper",
    kind: "bidi",
    control: "embedding",
    direction: "rtl",
    content,
  });
  const pending = documentOf(
    [deletion(10, "A", [start(1), run("Alpha"), mark(1)])],
    [deletion(11, "A", [wrapped([end(1)])]), run("Next.")],
  );
  expect(contents(decide(pending, [10], "reject").document)).toEqual([
    [start(1), run("Alpha"), mark(1)],
    [wrapped([end(1)]), run("Next.")],
  ]);
});

test("a mark an undecided move source still holds is not decided with the deletion around it", () => {
  const pending = documentOf(
    [
      deletion(9, "A", [
        run("Outer"),
        {
          type: "moveFrom",
          info: { id: 10, author: "B", date: "2024-01-01T00:00:00Z" },
          content: [start(1), run("Moved"), mark(1)],
        } as ParagraphContent,
      ]),
    ],
    [deletion(11, "B", [end(1)]), run("Next.")],
  );
  expect(contents(decide(pending, [9], "reject").document).at(1)).toEqual(
    contents(pending).at(1) ?? [],
  );
});

test("a mark an undecided deletion still strikes is not decided with the deletion around it", () => {
  const inner = deletion(10, "B", [start(1), run("Inner"), mark(1)]);
  const pending = documentOf(
    [deletion(9, "A", [run("Outer"), inner])],
    [deletion(11, "B", [end(1)]), run("Next.")],
  );
  const outer = decide(pending, [9], "reject").document;
  expect(contents(outer)).toEqual([
    [run("Outer"), inner],
    contents(pending).at(1) ?? [],
  ]);
  expect(contents(decide(outer, [10], "reject").document)).toEqual([
    [run("Outer"), start(1), run("Inner"), mark(1)],
    [end(1), run("Next.")],
  ]);
});

/** Where B's deletions hold A's struck mark's range markers alone. */
const MARKERS: Record<
  string,
  { pending: Document; rejected: ParagraphContent[][]; markers: string[] }
> = {
  "the range end": {
    pending: documentOf(
      [deletion(10, "A", [start(1), run("Alpha"), mark(1)])],
      [deletion(11, "B", [end(1)]), run("Next.")],
    ),
    rejected: [
      [start(1), run("Alpha"), mark(1)],
      [end(1), run("Next.")],
    ],
    markers: ["00000002"],
  },
  "the range start": {
    pending: documentOf(
      [run("Before."), deletion(11, "B", [start(1)])],
      [deletion(10, "A", [run("Alpha"), end(1), mark(1)])],
    ),
    rejected: [
      [run("Before."), start(1)],
      [run("Alpha"), end(1), mark(1)],
    ],
    markers: ["00000001"],
  },
  "both ends in one record": {
    pending: documentOf(
      [deletion(11, "B", [start(1), end(1)]), run("Before.")],
      [deletion(10, "A", [run("Alpha"), mark(1)])],
    ),
    rejected: [
      [start(1), end(1), run("Before.")],
      [run("Alpha"), mark(1)],
    ],
    markers: ["00000001"],
  },
  "each end in its own record": {
    pending: documentOf(
      [deletion(11, "B", [start(1)]), run("Before.")],
      [deletion(10, "A", [run("Alpha"), mark(1)])],
      [deletion(12, "B", [end(1)]), run("Next.")],
    ),
    rejected: [
      [start(1), run("Before.")],
      [run("Alpha"), mark(1)],
      [end(1), run("Next.")],
    ],
    markers: ["00000001", "00000003"],
  },
};

for (const [held, { pending, rejected, markers }] of Object.entries(MARKERS))
  for (const decision of ["accept", "reject"] as const) {
    test(`${decision}ing A's deletion of a mark decides B's deletion of ${held}, reports it and undoes it`, () => {
      const decided = decide(pending, [10], decision);
      if (decision === "reject") {
        expect(contents(decided.document)).toEqual(rejected);
        expect(commentIds(decided.document)).toEqual([1]);
      } else {
        expect(JSON.stringify(contents(decided.document))).not.toMatch(
          /"(?:deletion|comment\w+)"/u,
        );
        expect(commentIds(decided.document)).toEqual([]);
      }
      expect(decided.touched.modified).toEqual(expect.arrayContaining(markers));
      const undone = applyDocumentOps(
        decided.document,
        decided.inverse,
      ).unwrap().document;
      expect(equalForStaleness(undone, pending)).toBe(true);
    });

    test(`${decision}ing A's deletion of a mark in an opened file leaves no deletion of ${held} pending`, () => {
      const decided = decide(loaded(pending), [10], decision).document;
      expect(JSON.stringify(contents(decided))).not.toContain('"deletion"');
    });

    test(`${decision}ing A's deletion of a mark refuses a peer typing beside ${held}, as in any paragraph a decision touched`, () => {
      const ours = batchOf("ours", [resolveOp([10], decision)]);
      const effects = applyBatch(pending, ours.ops).unwrap().effects;
      const typed = transformBatch(
        batchOf("theirs", typing(markers.at(0) ?? "")),
        [{ ...ours, revision: 1, effects }],
      );
      expect(typed.isErr()).toBe(true);
      if (typed.isErr())
        expect(typed.error).toMatchObject({
          opType: DOCUMENT_OP_TYPES.INSERT_TEXT,
          overType: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        });
    });

    // A record holding both ends loses them when it alone is accepted.
    if (held === "both ends in one record") continue;
    for (const [peer, ops] of Object.entries(MARKER_DECISIONS))
      test(`${decision}ing A's deletion of a mark converges with a peer ${peer}, beside ${held}`, () => {
        const ours = batchOf("ours", [resolveOp([10], decision)]);
        const theirs = batchOf("theirs", ops);
        const afterOurs = applyBatch(pending, ours.ops).unwrap();
        const afterTheirs = applyBatch(pending, theirs.ops).unwrap();
        const left = applyBatch(
          afterOurs.document,
          transformBatch(theirs, [
            { ...ours, revision: 1, effects: afterOurs.effects },
          ]).unwrap().ops,
        ).unwrap().document;
        const right = applyBatch(
          afterTheirs.document,
          transformBatch(ours, [
            { ...theirs, revision: 1, effects: afterTheirs.effects },
          ]).unwrap().ops,
        ).unwrap().document;
        expect(contents(left)).toEqual(contents(right));
        expect(equalForStaleness(left, right)).toBe(true);
      });
  }

test("a marker deletion of another comment stays pending", () => {
  const pending = documentOf(
    [
      deletion(10, "A", [run("Alpha"), mark(1)]),
      start(2),
      run("Kept"),
      mark(2),
    ],
    [deletion(11, "A", [end(2)]), run("Next.")],
  );
  const rejected = decide(pending, [10], "reject");
  expect(contents(rejected.document).at(1)).toEqual(
    contents(pending).at(1) ?? [],
  );
});

test("a deletion holding words beside a marker is its own change", () => {
  const pending = documentOf(
    [deletion(10, "A", [start(1), run("Alpha"), mark(1)])],
    [deletion(11, "A", [run("Beta"), end(1)]), run("Next.")],
  );
  const rejected = decide(pending, [10], "reject");
  expect(contents(rejected.document).at(1)).toEqual(
    contents(pending).at(1) ?? [],
  );
});

test("a marker deletion in a content-locked control stays, so the lock refuses nothing else", () => {
  const ofMark = deletion(10, "A", [start(1), run("Alpha"), mark(1)]);
  const tail = [deletion(11, "A", [end(1)]), run("Held")];
  const properties = { sdtType: "richText" as const };
  for (const [lock, stays] of [
    [undefined, false],
    ["sdtLocked", false],
    ["contentLocked", true],
    ["sdtContentLocked", true],
  ] as const) {
    const held = { ...properties, ...(lock === undefined ? {} : { lock }) };
    const inline = documentOf(
      [ofMark],
      [
        {
          type: "inlineSdt",
          properties: held,
          content: tail,
        } as ParagraphContent,
      ],
    );
    const flat = documentOf([ofMark], tail);
    const block: Document = {
      package: {
        ...flat.package,
        document: {
          ...flat.package.document,
          content: flat.package.document.content.map((inner, index) =>
            index === 1 && inner.type === "paragraph"
              ? {
                  type: "blockSdt" as const,
                  properties: held,
                  content: [inner],
                }
              : inner,
          ),
        },
      },
    };
    for (const pending of [inline, block]) {
      const { document } = decide(pending, [10], "reject");
      expect(contents(document).at(0)).toEqual([
        start(1),
        run("Alpha"),
        mark(1),
      ]);
      expect(JSON.stringify(document).includes('"deletion"')).toBe(stays);
    }
  }
});

test("a marker deletion in a content-locked row or cell stays", () => {
  const flat = documentOf(
    [deletion(10, "A", [start(1), run("Alpha"), mark(1)])],
    [deletion(11, "A", [end(1)]), run("Held")],
  );
  for (const [lock, stays] of [
    ["sdtLocked", false],
    ["contentLocked", true],
    ["sdtContentLocked", true],
  ] as const) {
    const held = {
      contentControls: [{ sdtType: "richText" as const, lock }],
    };
    for (const [onRow, onCell] of [
      [held, {}],
      [{}, held],
    ]) {
      const pending: Document = {
        package: {
          ...flat.package,
          document: {
            ...flat.package.document,
            content: flat.package.document.content.map((inner, index) =>
              index === 1 && inner.type === "paragraph"
                ? {
                    type: "table" as const,
                    rows: [
                      {
                        type: "tableRow" as const,
                        ...onRow,
                        cells: [
                          {
                            type: "tableCell" as const,
                            ...onCell,
                            content: [inner],
                          },
                        ],
                      },
                    ],
                  }
                : inner,
            ),
          },
        },
      };
      const { document } = decide(pending, [10], "reject");
      expect(JSON.stringify(document).includes('"deletion"')).toBe(stays);
    }
  }
});

test("a range end between blocks stands for its comment", () => {
  const flat = documentOf(
    [deletion(10, "A", [start(1), run("One"), mark(1)])],
    [deletion(11, "A", [end(1), start(2)]), run("Kept"), mark(2)],
  );
  const pending: Document = {
    package: {
      ...flat.package,
      document: {
        ...flat.package.document,
        content: [...flat.package.document.content, end(2)],
      },
    },
  };
  for (const [decision, kept] of [
    ["reject", [1, 2]],
    ["accept", [2]],
  ] as const) {
    const { document } = decide(pending, [10], decision);
    expect(commentIds(document)).toEqual([...kept]);
    const left = JSON.stringify(document.package.document.content);
    expect(left.includes('"deletion"')).toBe(false);
    for (const anchor of [start(2), end(2), mark(2)])
      expect(left).toContain(JSON.stringify(anchor));
  }
});

test("accepting a mark's deletion never takes both range ends of a comment that stands", () => {
  const ofMark = deletion(10, "A", [start(1), run("One"), mark(1)]);
  for (const tail of [
    [deletion(11, "A", [end(1), start(2), end(2)]), run("Next.")],
    [
      deletion(11, "A", [end(1), start(2)]),
      deletion(12, "A", [end(1), end(2)]),
      run("Next."),
    ],
  ]) {
    const accepted = decide(
      documentOf([ofMark, run("Two"), mark(2)], tail),
      [10],
      "accept",
    ).document;
    expect(commentIds(accepted)).toEqual([2]);
    const left = JSON.stringify(contents(accepted));
    for (const anchor of [start(2), end(2), mark(2)])
      expect(left).toContain(JSON.stringify(anchor));
  }
});

test("a pending suggestion's marker deletion is not decided with an ordinary change, nor the reverse", () => {
  const ofMark = deletion(10, "A", [start(1), run("Alpha"), mark(1)]);
  const ofMarker = deletion(11, "A", [end(1)]);
  for (const pending of [
    documentOf([ofMark], [suggested(ofMarker), run("Next.")]),
    documentOf([suggested(ofMark)], [ofMarker, run("Next.")]),
  ]) {
    const rejected = decide(pending, [10], "reject");
    expect(contents(rejected.document).at(1)).toEqual(
      contents(pending).at(1) ?? [],
    );
  }
});

test("a suggestion's marker deletion is decided with the same suggestion's mark", () => {
  const pending = documentOf(
    [suggested(deletion(10, "A", [start(1), run("Alpha"), mark(1)]))],
    [suggested(deletion(11, "A", [end(1)])), run("Next.")],
  );
  const rejected = decide(pending, [10], "reject");
  expect(contents(rejected.document)).toEqual([
    [start(1), run("Alpha"), mark(1)],
    [end(1), run("Next.")],
  ]);
});
