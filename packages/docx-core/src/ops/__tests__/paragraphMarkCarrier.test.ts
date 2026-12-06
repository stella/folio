import { describe, expect, test } from "bun:test";

import type { Document, Paragraph, Table } from "../../model/document";
import { applyDocumentOp, applyDocumentOps } from "../apply";
import { paragraphMarkOutcome } from "../blockDeletion";
import { paragraphContentVerdict, paragraphHoldsContent } from "../offsets";
import {
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
} from "../types";

const resolveAccepted = (document: Document, revisionIds = [7]): Document => {
  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds,
    decision: REVISION_DECISIONS.ACCEPT,
  });
  if (result.isErr()) throw result.error;
  return result.value.document;
};

const table = {
  type: "table",
  rows: [
    {
      type: "tableRow",
      cells: [
        {
          type: "tableCell",
          content: [{ type: "paragraph", paraId: "00000002", content: [] }],
        },
      ],
    },
  ],
} as const satisfies Table;
const finalParagraph = {
  type: "paragraph",
  paraId: "00000003",
  content: [],
} as const satisfies Paragraph;

test("accepting an emptied paragraph-mark deletion removes its paragraph before a table", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      {
        type: "deletion",
        info: { ...info, id: 8 },
        content: [
          { type: "run", content: [{ type: "deletedText", text: "removed" }] },
        ],
      },
    ],
    pPrMark: { kind: "del", info },
  };
  const document: Document = {
    package: { document: { content: [paragraph, table, finalParagraph] } },
  };

  expect(resolveAccepted(document, [7, 8]).package.document.content).toEqual([
    table,
    finalParagraph,
  ]);
});

test("rejecting an empty inserted final paragraph after a table keeps it", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const first = { type: "paragraph", paraId: "00000001", content: [] } as const;
  const inserted: Paragraph = {
    type: "paragraph",
    paraId: "00000003",
    content: [],
    pPrMark: { kind: "ins", info },
  };
  const document: Document = {
    package: { document: { content: [first, table, inserted] } },
  };
  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [7],
    decision: REVISION_DECISIONS.REJECT,
  });
  if (result.isErr()) throw result.error;

  expect(result.value.document.package.document.content).toEqual([
    first,
    table,
    finalParagraph,
  ]);
});

describe("rejecting an inserted cell-final paragraph mark", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const kept: Paragraph = {
    type: "paragraph",
    paraId: "00000002",
    content: [{ type: "run", content: [{ type: "text", text: "kept" }] }],
  };
  const insertedFinal: Paragraph = {
    type: "paragraph",
    paraId: "00000004",
    content: [],
    pPrMark: { kind: "ins", info },
  };
  const inCell = (content: Paragraph[]): Document => ({
    package: {
      document: {
        content: [
          {
            type: "table",
            rows: [
              { type: "tableRow", cells: [{ type: "tableCell", content }] },
            ],
          },
          finalParagraph,
        ],
      },
    },
  });
  const rejected = (document: Document, revisionIds: number[]): Document => {
    const result = applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision: REVISION_DECISIONS.REJECT,
    });
    if (result.isErr()) throw result.error;
    return result.value.document;
  };

  test("leaves the paragraph before it to end the cell", () => {
    expect(rejected(inCell([kept, insertedFinal]), [7])).toEqual(
      inCell([kept]),
    );
  });

  test("restores a cell whose paragraph a later one replaced", () => {
    // The cell's text deleted, its mark handed to an inserted paragraph.
    const replaced: Paragraph = {
      type: "paragraph",
      paraId: "00000002",
      content: [
        {
          type: "deletion",
          info: { ...info, id: 8 },
          content: [{ type: "run", content: [{ type: "text", text: "kept" }] }],
        },
      ],
      pPrMark: { kind: "del", info: { ...info, id: 9 } },
    };
    const replacement: Paragraph = {
      ...insertedFinal,
      content: [
        {
          type: "insertion",
          info: { ...info, id: 10 },
          content: [
            { type: "run", content: [{ type: "text", text: "added" }] },
          ],
        },
      ],
    };
    expect(rejected(inCell([replaced, replacement]), [7, 8, 9, 10])).toEqual(
      inCell([kept]),
    );
  });

  test("keeps a cell's only paragraph as its terminator", () => {
    expect(rejected(inCell([insertedFinal]), [7])).toEqual(
      inCell([{ type: "paragraph", paraId: "00000004", content: [] }]),
    );
  });
});

test("accepting a mark deletion before a table hands the bookmark the paragraph held to its first cell", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      { type: "bookmarkStart", id: 1, name: "kept" },
      { type: "bookmarkEnd", id: 1 },
    ],
    pPrMark: { kind: "del", info },
  };
  const document: Document = {
    package: { document: { content: [paragraph, table, finalParagraph] } },
  };

  // No paragraph stands before it, so the table's first cell takes the
  // bookmark, as it takes an unhosted comment anchor.
  expect(resolveAccepted(document).package.document.content).toEqual([
    {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [
                    { type: "bookmarkStart", id: 1, name: "kept" },
                    { type: "bookmarkEnd", id: 1 },
                  ],
                },
              ],
            },
          ],
        },
      ],
    },
    finalParagraph,
  ]);
});

test("accepting a mark deletion before a table hosts an unhosted comment anchor in its first cell", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [{ type: "commentRangeEnd", id: 1 }],
    pPrMark: { kind: "del", info },
  };
  const document: Document = {
    package: { document: { content: [paragraph, table, finalParagraph] } },
  };
  expect(paragraphHoldsContent(paragraph)).toBe(false);

  const applied = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [7],
    decision: REVISION_DECISIONS.ACCEPT,
  });
  if (applied.isErr()) throw applied.error;
  expect(applied.value.document.package.document.content).toEqual([
    {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [{ type: "commentRangeEnd", id: 1 }],
                },
              ],
            },
          ],
        },
      ],
    },
    finalParagraph,
  ]);
});

test("accepting a mark deletion before a table moves mixed carriers together to the paragraph before", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const before: Paragraph = {
    type: "paragraph",
    paraId: "00000005",
    content: [
      { type: "commentRangeStart", id: 1 },
      { type: "run", content: [{ type: "text", text: "said" }] },
    ],
  };
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      { type: "commentRangeEnd", id: 1 },
      { type: "bookmarkStart", id: 3, name: "kept" },
      { type: "bookmarkEnd", id: 3 },
    ],
    pPrMark: { kind: "del", info },
  };
  const document: Document = {
    package: {
      document: { content: [before, paragraph, table, finalParagraph] },
    },
  };

  expect(resolveAccepted(document).package.document.content).toEqual([
    {
      ...before,
      content: [...before.content, ...paragraph.content],
    },
    table,
    finalParagraph,
  ]);
});

test("accepting a non-empty paragraph-mark deletion runs it into the first cell paragraph", () => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [{ type: "run", content: [{ type: "text", text: "kept" }] }],
    pPrMark: {
      kind: "del",
      info: { id: 7, author: "Reviewer", date: "2026-10-19" },
    },
  };
  const document: Document = {
    package: { document: { content: [paragraph, table, finalParagraph] } },
  };

  expect(resolveAccepted(document).package.document.content).toEqual([
    {
      ...table,
      rows: [
        {
          ...table.rows[0],
          cells: [
            {
              ...table.rows[0].cells[0],
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [
                    { type: "run", content: [{ type: "text", text: "kept" }] },
                  ],
                },
              ],
            },
          ],
        },
      ],
    },
    finalParagraph,
  ]);
});

test("rejecting a marker-only inline content control hands it to the following table's first cell and keeps the table's own fields", () => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      {
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 1, tag: "clause" },
        content: [
          {
            type: "hyperlink",
            rId: "rId9",
            href: "https://example.org",
            children: [{ type: "bookmarkStart", id: 1, name: "_Link" }],
          },
        ],
      },
    ],
    propertyChanges: [
      {
        type: "paragraphPropertyChange",
        info: { id: 1, author: "A" },
        previousFormatting: { alignment: "end" },
      },
    ],
    pPrMark: { kind: "ins", info: { id: 2, author: "A" } },
  };
  const followingTable = {
    ...table,
    columnWidths: [2400, 2400],
    rows: [
      {
        ...table.rows[0],
        preservedAttributes: [
          {
            namespace:
              "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
            name: "rsidTr",
            value: "00ABCDEF",
          },
        ],
      },
    ],
  } as const;
  const document: Document = {
    package: {
      document: { content: [paragraph, followingTable, finalParagraph] },
    },
  };

  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [2],
    decision: REVISION_DECISIONS.REJECT,
  });
  if (result.isErr()) throw result.error;

  // No paragraph stands before it, so the table's first cell takes what it
  // held, and the table keeps its own fields.
  const [control] = paragraph.content;
  expect(result.value.document.package.document.content).toEqual([
    {
      ...followingTable,
      rows: [
        {
          ...followingTable.rows[0],
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: [control],
                },
              ],
            },
          ],
        },
      ],
    },
    finalParagraph,
  ]);
  expect(result.value.touched.modified).toContain("00000002");
});

test("only atomic fields make marker-only inline containers paragraph content", () => {
  const marker = { type: "bookmarkStart", id: 1, name: "_Link" } as const;
  const hyperlink = {
    type: "hyperlink",
    rId: "rId9",
    children: [marker],
  } as const;

  expect(
    paragraphHoldsContent({ type: "paragraph", content: [hyperlink] }),
  ).toBe(false);
  expect(
    paragraphHoldsContent({
      type: "paragraph",
      content: [
        {
          type: "inlineSdt",
          properties: { sdtType: "richText" },
          content: [hyperlink],
        },
      ],
    }),
  ).toBe(false);
  expect(
    paragraphHoldsContent({
      type: "paragraph",
      content: [
        {
          type: "simpleField",
          instruction: "PAGE",
          fieldType: "PAGE",
          content: [hyperlink],
        },
      ],
    }),
  ).toBe(true);
});

test("the one paragraph-content rule counts width, not positions or layout caches", () => {
  expect(
    paragraphContentVerdict({ width: 0, zeroWidthItems: ["commentRangeEnd"] }),
  ).toBe(false);
  expect(
    paragraphContentVerdict({ width: 0, zeroWidthItems: ["bookmarkStart"] }),
  ).toBe(false);
  expect(
    paragraphContentVerdict({
      width: 0,
      zeroWidthItems: ["renderedPageBreak", "noteMarker"],
    }),
  ).toBe(false);
  expect(paragraphContentVerdict({ width: 1, zeroWidthItems: [] })).toBe(true);
  expect(
    paragraphHoldsContent({
      type: "paragraph",
      content: [{ type: "run", content: [{ type: "renderedPageBreak" }] }],
    }),
  ).toBe(false);
  expect(
    paragraphHoldsContent({
      type: "paragraph",
      content: [{ type: "commentRangeEnd", id: 1 }],
    }),
  ).toBe(false);
});

test("refuses one owned reason when an empty mark precedes a table cell that starts with a content control", () => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [],
    pPrMark: { kind: "ins", info: { id: 7, author: "Reviewer" } },
  };
  const controlTable: Table = {
    type: "table",
    rows: [
      {
        type: "tableRow",
        cells: [
          {
            type: "tableCell",
            content: [
              {
                type: "blockSdt",
                properties: { sdtType: "richText", id: 20 },
                content: [
                  { type: "paragraph", paraId: "00000002", content: [] },
                ],
              },
              { type: "paragraph", paraId: "00000004", content: [] },
            ],
          },
        ],
      },
    ],
  };
  const document: Document = {
    package: {
      document: { content: [paragraph, controlTable, finalParagraph] },
    },
  };

  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
    story: OP_STORIES.MAIN,
    revisionIds: [7],
    decision: REVISION_DECISIONS.REJECT,
  });

  expect(result.isErr() && result.error.reason).toBe("untrackable");
});

describe("paragraphMarkOutcome", () => {
  test.each([
    {
      follows: "paragraph",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      expected: "join",
    },
    {
      follows: "paragraph",
      holdsContent: true,
      markWasAdded: true,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      expected: "join",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      tableRemovalIsTrackable: false,
      precededByBlock: true,
      expected: "remove",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      tableRemovalIsTrackable: false,
      expected: "refuse",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      tableRemovalIsTrackable: false,
      needsFollowingCommentHost: true,
      expected: "refuse",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: true,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: true,
      expected: "remove",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: true,
      needsFollowingCommentHost: true,
      expected: "run-in",
    },
    // Anchors stay before a table whose receiver is still pending review.
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      followingTableReceiverPending: true,
      needsFollowingCommentHost: true,
      expected: "keep",
    },
    {
      follows: "table",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      followingTableReceiverPending: true,
      expected: "remove",
    },
    {
      follows: "table",
      holdsContent: true,
      markWasAdded: false,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: true,
      expected: "run-in",
    },
    {
      follows: "table",
      holdsContent: true,
      markWasAdded: true,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      expected: "keep",
    },
    {
      follows: "nothing",
      holdsContent: false,
      markWasAdded: true,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      expected: "remove",
    },
    {
      follows: "nothing",
      holdsContent: false,
      markWasAdded: false,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      expected: "keep",
    },
    {
      follows: "nothing",
      holdsContent: false,
      markWasAdded: true,
      containerStillEndsWithParagraph: false,
      followingTableCanReceiveRunIn: false,
      expected: "keep",
    },
    {
      follows: "nothing",
      holdsContent: true,
      markWasAdded: true,
      containerStillEndsWithParagraph: true,
      followingTableCanReceiveRunIn: false,
      expected: "keep",
    },
  ] as const)(
    "returns $expected for $follows",
    ({ expected, holdsContent, ...input }) => {
      const verdict = paragraphContentVerdict({
        width: holdsContent ? 1 : 0,
        zeroWidthItems: [],
      });
      expect(
        paragraphMarkOutcome({ ...input, holdsContent: verdict }).kind,
      ).toBe(expected);
    },
  );
});

test("deleting a bookmark-only paragraph directly before a table runs the bookmark into the table", () => {
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [
      { type: "bookmarkStart", id: 1, name: "kept" },
      { type: "bookmarkEnd", id: 1 },
    ],
  };
  const document: Document = {
    package: { document: { content: [paragraph, table, finalParagraph] } },
  };

  const result = applyDocumentOp(document, {
    type: DOCUMENT_OP_TYPES.DELETE_BLOCKS,
    story: OP_STORIES.MAIN,
    blockIds: ["00000001"],
  });

  // As accepting its tracked deletion does: the paragraph goes and the
  // table's first paragraph takes what it held.
  expect(result.unwrap().document.package.document.content).toEqual([
    {
      ...table,
      rows: [
        {
          ...table.rows[0],
          cells: [
            {
              ...table.rows[0].cells[0],
              content: [
                {
                  type: "paragraph",
                  paraId: "00000002",
                  content: paragraph.content,
                },
              ],
            },
          ],
        },
      ],
    },
    finalParagraph,
  ]);
});

test("a mark resolved across a range boundary standing before a table takes the boundary in at the seam", () => {
  const info = { id: 7, author: "Reviewer", date: "2026-10-19" };
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    content: [{ type: "run", content: [{ type: "text", text: "outside" }] }],
    pPrMark: { kind: "del", info },
  };
  const ranged = {
    ...table,
    rows: [
      {
        ...table.rows[0],
        cells: [
          {
            ...table.rows[0].cells[0],
            content: [
              {
                type: "paragraph",
                paraId: "00000002",
                content: [
                  { type: "run", content: [{ type: "text", text: "inside" }] },
                  { type: "bookmarkEnd", id: 1 },
                ],
              },
            ],
          },
        ],
      },
    ],
  } as const;
  const document: Document = {
    package: {
      document: {
        content: [
          paragraph,
          { type: "bookmarkStart", id: 1, name: "kept" },
          ranged,
          finalParagraph,
        ],
      },
    },
  };

  const resolve = (decision: RevisionDecision) =>
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [7],
      decision,
    }).unwrap();
  const accepted = resolve(REVISION_DECISIONS.ACCEPT);
  const [first, second] = accepted.document.package.document.content;
  expect(second).toBe(finalParagraph);
  if (first?.type !== "table") throw new TypeError("Expected the table first.");
  // The words ran in; the bookmark that started between them and the table
  // now starts where the table's own words begin, so the range is unchanged.
  expect(first.rows[0]?.cells[0]?.content).toEqual([
    {
      type: "paragraph",
      paraId: "00000002",
      content: [
        { type: "run", content: [{ type: "text", text: "outside" }] },
        { type: "bookmarkStart", id: 1, name: "kept" },
        { type: "run", content: [{ type: "text", text: "inside" }] },
        { type: "bookmarkEnd", id: 1 },
      ],
    },
  ]);
  expect(
    applyDocumentOps(accepted.document, accepted.inverse).unwrap().document,
  ).toStrictEqual(document);
  const rejected = resolve(REVISION_DECISIONS.REJECT);
  const kept = rejected.document.package.document.content;
  const { pPrMark: _mark, ...unmarked } = paragraph;
  expect(kept.at(0)).toEqual(unmarked);
  expect(kept.slice(1)).toEqual(document.package.document.content.slice(1));
});

test("rejecting an inserted bookmark and paragraph mark preserves their gap before a table", () => {
  const start = { type: "bookmarkStart", id: 1, name: "kept" } as const;
  const end = { type: "bookmarkEnd", id: 1 } as const;
  const paragraph: Paragraph = {
    type: "paragraph",
    paraId: "00000001",
    pPrMark: { kind: "ins", info: { id: 7, author: "A" } },
    content: [
      { type: "insertion", info: { id: 8, author: "B" }, content: [start] },
    ],
  };
  const document: Document = {
    package: {
      document: { content: [paragraph, end, table, finalParagraph] },
    },
  };
  const reject = (source: Document, revisionIds: number[]) =>
    applyDocumentOp(source, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision: REVISION_DECISIONS.REJECT,
    }).unwrap();

  const bulk = reject(document, [7, 8]);
  const inTurn = reject(reject(document, [8]).document, [7]);
  expect(bulk.document).toStrictEqual(inTurn.document);
  expect(bulk.document.package.document.content).toStrictEqual([
    start,
    end,
    table,
    finalParagraph,
  ]);
  expect(
    applyDocumentOps(bulk.document, bulk.inverse).unwrap().document,
  ).toStrictEqual(document);
});

test.each(["table", "row", "nested table"] as const)(
  "a mark cannot run across a standing boundary ahead of a leading %s marker",
  (carrier) => {
    const end = { index: 0, marker: { type: "bookmarkEnd", id: 1 } } as const;
    const emptyCell = {
      type: "tableCell",
      content: [{ type: "paragraph", paraId: "00000002", content: [] }],
    } satisfies Table["rows"][number]["cells"][number];
    const inner: Table = {
      type: "table",
      rows: [{ type: "tableRow", cells: [emptyCell] }],
      bookmarks: [end],
    };
    const ranged: Table =
      carrier === "table"
        ? inner
        : {
            ...table,
            rows: [
              {
                ...table.rows[0],
                ...(carrier === "row" ? { bookmarks: [end] } : {}),
                cells: [
                  {
                    ...emptyCell,
                    content:
                      carrier === "row"
                        ? emptyCell.content
                        : [
                            inner,
                            {
                              type: "paragraph",
                              paraId: "00000004",
                              content: [],
                            },
                          ],
                  },
                ],
              },
            ],
          };
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                { type: "run", content: [{ type: "text", text: "outside" }] },
              ],
              pPrMark: {
                kind: "del",
                info: { id: 7, author: "Reviewer", date: "2026-10-19" },
              },
            },
            { type: "bookmarkStart", id: 1, name: "kept" },
            ranged,
            { ...finalParagraph, content: [] },
          ],
        },
      },
    };
    const operation = {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [7],
      decision: REVISION_DECISIONS.ACCEPT,
    } as const;
    const accepted = applyDocumentOp(document, operation);
    expect(accepted.isErr()).toBe(true);
    if (accepted.isErr())
      expect(accepted.error.blockedParagraphMarkRevisionId).toBe(7);
    const rejected = applyDocumentOp(document, {
      ...operation,
      decision: REVISION_DECISIONS.REJECT,
    }).unwrap();
    expect(rejected.document.package.document.content.slice(1)).toEqual(
      document.package.document.content.slice(1),
    );
  },
);
