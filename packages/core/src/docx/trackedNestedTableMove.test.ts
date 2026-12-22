import { expect, test } from "bun:test";

import { gridColumnOf, gridSpanInColumns } from "@stll/docx-core/model";
import {
  applyDocumentOp,
  applyDocumentOps,
  compileEditorIntent,
  createEditorIntentIdAllocator,
  DOCUMENT_OP_REFUSAL_REASONS,
  DOCUMENT_OP_TYPES,
  type EditorIntent,
  normalizeForOps,
  OP_STORIES,
  REVISION_DECISIONS,
  type RevisionDecision,
  type TableIntentOperation,
} from "@stll/docx-core/ops";

import { getTrackedChangeGroupsForIds } from "../ai-edits/read";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import type {
  BlockContent,
  Document,
  Paragraph,
  Run,
  Table,
  TableCell,
} from "../types/document";
import { expectFreshBookmarkCopy } from "./__tests__/freshBookmarkCopy";
import { FOLIO_REVIEW_HISTORY_NAMESPACE } from "./reviewHistoryNamespace";
import { serializeParagraph } from "./serializer/paragraphSerializer";
import { serializeTable } from "./serializer/tableSerializer";
import { parseTable } from "./tableParser";
import { parseXmlDocument } from "./xmlParser";

const paragraph = (paraId: string, text?: string): Paragraph => ({
  type: "paragraph",
  paraId,
  content:
    text === undefined
      ? []
      : [{ type: "run", content: [{ type: "text", text }] }],
});
const cell = (...content: TableCell["content"]): TableCell => ({
  type: "tableCell",
  content,
});
const nested: Table = {
  type: "table",
  columnWidths: [900],
  rows: [
    { type: "tableRow", cells: [cell(paragraph("00000003", "Nested 1"))] },
    { type: "tableRow", cells: [cell(paragraph("00000004", "Nested 2"))] },
  ],
};

const nestedWithProperties = {
  ...nested,
  formatting: { justification: "center" },
  propertyChanges: [
    {
      type: "tablePropertyChange",
      info: { id: 41, author: "Earlier" },
      previousFormatting: { justification: "right" },
    },
  ],
  rows: [
    {
      type: "tableRow",
      formatting: { cantSplit: true },
      propertyChanges: [
        {
          type: "tableRowPropertyChange",
          info: { id: 42, author: "Earlier" },
          previousFormatting: { cantSplit: false },
        },
      ],
      cells: [
        {
          ...cell(paragraph("00000003", "Nested property change")),
          formatting: { width: { type: "dxa", value: 900 } },
          propertyChanges: [
            {
              type: "tableCellPropertyChange",
              info: { id: 43, author: "Earlier" },
              previousFormatting: { width: { type: "dxa", value: 700 } },
            },
          ],
        },
      ],
    },
  ],
} satisfies Table;

const nestedWithCellRecords = {
  type: "table",
  columnWidths: [900, 1100],
  rows: [
    {
      type: "tableRow",
      cells: [
        {
          ...cell(paragraph("00000003", "Earlier cell deletion")),
          structuralChange: {
            type: "tableCellDeletion",
            info: { id: 44, author: "Earlier" },
          },
        },
        {
          ...cell(paragraph("00000004", "Retained cell")),
          formatting: { width: { type: "dxa", value: 1100 } },
          propertyChanges: [
            {
              type: "tableCellPropertyChange",
              info: { id: 45, author: "Earlier" },
              previousFormatting: { width: { type: "dxa", value: 1000 } },
              previousStructuralChange: {
                type: "tableCellInsertion",
                info: { id: 46, author: "Earlier" },
              },
            },
          ],
        },
      ],
    },
  ],
} satisfies Table;

const parseSavedTable = (xml: string): Table => {
  const element = parseXmlDocument(
    xml.replace(
      "<w:tbl",
      `<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:folio="${FOLIO_REVIEW_HISTORY_NAMESPACE}"`,
    ),
  );
  if (element === null) throw new TypeError("Expected well-formed table XML.");
  const parsed = parseTable(element, new Map(), null, null, null, null);
  if (parsed === undefined) throw new TypeError("Expected a reopened table.");
  return parsed;
};

const tableOf = (document: Document): Table => {
  const block = document.package.document.content.at(0);
  if (block?.type !== "table") throw new TypeError("Expected a table.");
  return block;
};

test.each(["table", "row", "paragraph", "block", "equation"] as const)(
  "tracked horizontal merges keep nested %s bookmark pairs and their local links",
  (placement) => {
    const name = "NestedClause";
    const start = { type: "bookmarkStart", id: 77, name } as const;
    const end = { type: "bookmarkEnd", id: 77 } as const;
    const bookmarks = [
      { index: 0, marker: start },
      { index: 1, marker: end },
    ] satisfies NonNullable<Table["bookmarks"]>;
    // ISO/IEC 29500-1 §22.1.2.77 permits bookmarks inside an equation.
    const formula = ({ id, name: anchorName }: { id: number; name: string }) =>
      ({
        type: "mathEquation",
        display: "inline",
        ommlXml:
          '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
          `<w:bookmarkStart w:id="${id}" w:name="${anchorName}"/><m:r><m:t>x</m:t></m:r><w:bookmarkEnd w:id="${id}"/></m:oMath>`,
      }) as const;
    const link: Paragraph = {
      ...paragraph("00000003"),
      content: [
        ...(placement === "paragraph" ? [start] : []),
        {
          type: "hyperlink",
          anchor: name,
          children: [
            { type: "run", content: [{ type: "text", text: "Clause" }] },
          ],
        },
        ...(placement === "paragraph" ? [end] : []),
        ...(placement === "equation" ? [formula(start)] : []),
      ],
    };
    const moved: Table = {
      type: "table",
      columnWidths: [900],
      ...(placement === "table" ? { bookmarks } : {}),
      rows: [
        {
          type: "tableRow",
          ...(placement === "row" ? { bookmarks } : {}),
          cells: [
            placement === "block"
              ? cell(start, link, end, paragraph("00000005"))
              : cell(link),
          ],
        },
      ],
    };
    const table: Table = {
      type: "table",
      columnWidths: [1000, 1400],
      rows: [
        {
          type: "tableRow",
          cells: [
            cell(paragraph("00000001", "Owner")),
            cell(moved, paragraph("00000002")),
          ],
        },
      ],
    };
    const outside: Paragraph = {
      ...paragraph("00000004"),
      content:
        placement === "equation"
          ? [formula({ id: 1, name: "foliobookmark1" })]
          : [
              { type: "bookmarkStart", id: 1, name: "foliobookmark1" },
              { type: "run", content: [{ type: "text", text: "Outside" }] },
              { type: "bookmarkEnd", id: 1 },
            ],
    };
    const withTable = (block: Table): Document => ({
      package: { document: { content: [block, outside] } },
    });
    const original = withTable(table);
    const operation = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
    } as const;
    const intent = { type: "table", operation } as const;
    const ids = createEditorIntentIdAllocator()(original, intent).unwrap();
    const { ops } = compileEditorIntent(original, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: ids.revisionId,
          author: "Reviewer",
          date: "2026-11-27T00:00:00Z",
        },
        newIds: ids.newIds,
      },
    }).unwrap();
    const pending = applyDocumentOps(original, ops).unwrap();
    expect(
      applyDocumentOps(pending.document, pending.inverse).unwrap().document,
    ).toStrictEqual(original);
    const xml = serializeTable(tableOf(pending.document), serializeParagraph);
    const copyId = expectFreshBookmarkCopy(
      xml + serializeParagraph(outside),
      "FolioBookmark2",
    );
    const reopened = parseSavedTable(xml);
    const formatting = reopened.formatting;
    const grid = formatting?.gridChange;
    const geometry = grid?.geometryChange;
    if (grid === undefined || geometry?.type !== "mergeCells")
      throw new TypeError("Expected reopened merge records.");
    const nestedMove = geometry.nestedMoves?.at(0);
    expect(nestedMove?.bookmarks).toEqual([
      [
        { id: 77, name },
        { id: copyId, name: "FolioBookmark2" },
      ],
    ]);
    const resolution = {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [grid.id],
    } as const;
    const direct = applyDocumentOp(original, {
      ...operation,
      newBlockIds: [],
    }).unwrap().document;
    for (const decision of Object.values(REVISION_DECISIONS)) {
      const reviewed = applyDocumentOp(withTable(reopened), {
        ...resolution,
        decision,
      }).unwrap().document;
      const expected =
        decision === REVISION_DECISIONS.ACCEPT ? direct : original;
      const expectedTable = parseSavedTable(
        serializeTable(tableOf(expected), serializeParagraph),
      );
      const reviewedTable = tableOf(reviewed);
      expect(projection(reviewedTable)).toEqual(projection(expectedTable));
      const nestedXml = (outer: Table) =>
        outer.rows.flatMap(({ cells }) =>
          cells.flatMap(({ content }) =>
            content.flatMap((block) =>
              block.type === "table"
                ? [serializeTable(block, serializeParagraph)]
                : [],
            ),
          ),
        );
      expect(nestedXml(reviewedTable)).toEqual(nestedXml(expectedTable));
    }
    if (nestedMove === undefined)
      throw new TypeError("Expected a nested move.");
    const stale = withTable({
      ...reopened,
      formatting: {
        ...formatting,
        gridChange: {
          ...grid,
          geometryChange: {
            ...geometry,
            nestedMoves: [
              {
                ...nestedMove,
                bookmarks: [
                  [
                    { id: 77, name },
                    { id: 1, name: "foliobookmark1" },
                  ],
                ],
              },
            ],
          },
        },
      },
    });
    const refused = applyDocumentOp(stale, {
      ...resolution,
      decision: REVISION_DECISIONS.ACCEPT,
    });
    expect(refused.isErr() && refused.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  },
);

test("a moved nested table keeps proofing endpoints that cross rows", () => {
  // ISO/IEC 29500-1 §17.13.8.1 pairs proofErr endpoints by kind and
  // document order. Keep both positions when the whole range is copied.
  const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const proof = (type: "spellStart" | "spellEnd") =>
    ({
      type: "preservedInline",
      text: "",
      xml: `<w:proofErr xmlns:w="${w}" w:type="${type}"/>`,
    }) as const;
  const first = paragraph("00000003", "Mis");
  const last = paragraph("00000004", "spelling");
  const withEnd = { ...last, content: [...last.content, proof("spellEnd")] };
  const make = (endOutside: boolean): Document => ({
    package: {
      document: {
        content: [
          {
            type: "table",
            columnWidths: [1000, 1200],
            rows: [
              {
                type: "tableRow",
                cells: [
                  cell(paragraph("00000001", "Owner")),
                  cell(
                    {
                      ...nested,
                      rows: [
                        {
                          type: "tableRow",
                          cells: [
                            cell({
                              ...first,
                              content: [proof("spellStart"), ...first.content],
                            }),
                          ],
                        },
                        {
                          type: "tableRow",
                          cells: [cell(endOutside ? last : withEnd)],
                        },
                      ],
                    },
                    paragraph("00000002"),
                  ),
                ],
              },
            ],
          },
          endOutside
            ? { ...withEnd, paraId: "00000005" }
            : paragraph("00000005"),
        ],
      },
    },
  });
  const propose = (document: Document) => {
    const intent = {
      type: "table",
      operation: {
        type: DOCUMENT_OP_TYPES.MERGE_CELLS,
        story: OP_STORIES.MAIN,
        blockId: "00000001",
        top: 0,
        bottom: 1,
        left: 0,
        right: 2,
      },
    } as const;
    const ids = createEditorIntentIdAllocator()(document, intent).unwrap();
    return compileEditorIntent(document, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: ids.revisionId,
          author: "Reviewer",
          date: "2026-11-28T00:00:00Z",
        },
        newIds: ids.newIds,
      },
    }).andThen(({ ops }) => applyDocumentOps(document, ops));
  };
  const source = make(false);
  const pending = propose(source).unwrap();
  expect(
    applyDocumentOps(pending.document, pending.inverse).unwrap().document,
  ).toStrictEqual(source);
  const pendingXml = serializeTable(
    tableOf(pending.document),
    serializeParagraph,
  );
  expect(pendingXml.match(/spell(?:Start|End)/g)).toEqual([
    "spellStart",
    "spellEnd",
    "spellStart",
    "spellEnd",
  ]);

  const table = parseSavedTable(pendingXml);
  const reopened = {
    package: { document: { content: [table, paragraph("00000005")] } },
  };
  const grid = table.formatting?.gridChange;
  if (grid === undefined)
    throw new TypeError("Expected the saved grid revision.");
  for (const decision of Object.values(REVISION_DECISIONS)) {
    const settled = applyDocumentOp(normalizeForOps(reopened), {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [grid.id],
      decision,
    }).unwrap().document;
    const xml = serializeTable(tableOf(settled), serializeParagraph);
    expect(xml.match(/spell(?:Start|End)/g)).toEqual([
      "spellStart",
      "spellEnd",
    ]);
  }
  expect(propose(make(true)).isErr()).toBe(true);
});

const projection = (table: Table): unknown =>
  table.rows.map((row) =>
    row.cells.map((item) => ({
      span: gridSpanInColumns(item.formatting?.gridSpan),
      merge: item.formatting?.vMerge,
      content: item.content.map((block) => {
        if (block.type === "table") return projection(block);
        if (block.type === "paragraph")
          return {
            paraId: block.paraId,
            content: block.content,
            alignment: block.formatting?.alignment,
          };
        return block;
      }),
    })),
  );

test.each(["plain", "hyperlink", "bidi", "control", "editor-cut"] as const)(
  "earlier inline, formatting and break revisions stay reviewable in a nested table move (%s)",
  (carrier) => {
    const stamp = (id: number) => ({
      id,
      author: "Earlier",
      date: "2026-11-27T00:00:00Z",
    });
    const deletion = {
      type: "deletion",
      info: stamp(42),
      content: [{ type: "run", content: [{ type: "text", text: "Old " }] }],
    } satisfies Paragraph["content"][number];
    const carried = {
      plain: deletion,
      "editor-cut": deletion,
      hyperlink: deletion,
      bidi: {
        type: "inlineWrapper",
        kind: "bidi",
        control: "embedding",
        content: [deletion],
      },
      control: {
        type: "inlineSdt",
        properties: { sdtType: "richText", id: 61 },
        content: [deletion],
      },
    } satisfies Record<typeof carrier, Paragraph["content"][number]>;
    const runs = [
      {
        type: "run",
        formatting: { italic: true },
        content: [{ type: "text", text: "Prior " }],
      },
      {
        type: "run",
        content: [{ type: "text", text: "clause" }],
        formatting: { bold: true },
        propertyChanges: [
          {
            type: "runPropertyChange",
            info: stamp(44),
            boundaryJoins: ["before"],
            previousFormatting: { italic: true },
          },
        ],
      },
    ] satisfies Run[];
    const marked: Paragraph = {
      ...paragraph("00000003"),
      formatting: { alignment: "center" },
      propertyChanges: [
        {
          type: "paragraphPropertyChange",
          info: stamp(43),
          previousFormatting: { alignment: "right" },
        },
      ],
      content: [
        ...(carrier === "editor-cut"
          ? []
          : [
              {
                type: "insertion",
                info: stamp(41),
                content: [
                  { type: "run", content: [{ type: "text", text: "New " }] },
                ],
              } satisfies Paragraph["content"][number],
            ]),
        carried[carrier],
        ...(carrier === "hyperlink"
          ? [{ type: "hyperlink" as const, anchor: "Target", children: runs }]
          : runs),
        ...(carrier === "editor-cut"
          ? paragraph("0000000A", "Tail words").content
          : []),
      ],
    };
    const moved: Table = {
      ...nested,
      rows: [
        {
          type: "tableRow",
          cells: [
            cell(
              marked,
              {
                ...paragraph("00000006", "Look "),
                pPrMark: { kind: "del", info: stamp(45) },
              },
              {
                ...paragraph("00000007", "here "),
                pPrMark: { kind: "ins", info: stamp(46) },
              },
              paragraph("00000008", "now"),
            ),
          ],
        },
      ],
    };
    const table: Table = {
      type: "table",
      columnWidths: [1000, 1400],
      rows: [
        {
          type: "tableRow",
          cells: [
            cell(paragraph("00000001", "Owner")),
            cell(moved, paragraph("00000002")),
          ],
        },
      ],
    };
    const withTable = (block: Table): Document => ({
      package: { document: { content: [block, paragraph("00000004")] } },
    });
    const initial = withTable(table);
    const original =
      carrier === "editor-cut"
        ? applyDocumentOp(initial, {
            type: DOCUMENT_OP_TYPES.INSERT_CONTENT,
            at: { story: OP_STORIES.MAIN, blockId: "00000003", offset: 18 },
            slice: {
              openStart: 0,
              openEnd: 0,
              content: [
                { type: "run", content: [{ type: "text", text: "New " }] },
              ],
            },
            seamPolicy: "merge-plain-runs",
            revision: stamp(41),
          }).unwrap().document
        : initial;
    if (carrier === "editor-cut") {
      const block = tableOf(original).rows.at(0)?.cells.at(1)?.content.at(0);
      const edited =
        block?.type === "table"
          ? block.rows.at(0)?.cells.at(0)?.content.at(0)
          : undefined;
      expect(
        edited?.type === "paragraph" &&
          edited.content.some(
            (item) =>
              item.type === "insertion" &&
              item.info.id === 41 &&
              item.resolutionJoins !== undefined,
          ),
      ).toBe(true);
    }
    const operation = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
    } as const;
    const intent = { type: "table", operation } as const;
    const ids = createEditorIntentIdAllocator()(original, intent).unwrap();
    const { ops } = compileEditorIntent(original, {
      intent,
      mode: {
        type: "suggesting",
        revision: stamp(ids.revisionId),
        newIds: ids.newIds,
      },
    }).unwrap();
    const pending = applyDocumentOps(original, ops).unwrap();
    expect(
      applyDocumentOps(pending.document, pending.inverse).unwrap().document,
    ).toStrictEqual(original);
    const reopened = normalizeForOps(
      withTable(
        parseSavedTable(
          serializeTable(tableOf(pending.document), serializeParagraph),
        ),
      ),
    );
    const grid = tableOf(reopened).formatting?.gridChange;
    const geometry = grid?.geometryChange;
    const aliases =
      geometry?.type === "mergeCells"
        ? geometry.nestedMoves?.at(0)?.revisions
        : undefined;
    if (grid === undefined || aliases === undefined)
      throw new TypeError("Expected paired run revision handoffs.");
    expect(aliases.map(([id]) => id)).toEqual(
      carrier === "editor-cut"
        ? [42, 44, 41, 43, 45, 46]
        : [41, 42, 44, 43, 45, 46],
    );
    const projected = toProseDoc(reopened, { tableReviewGeometry: "physical" });
    for (const [authored, copied] of aliases)
      expect(
        getTrackedChangeGroupsForIds(projected, [authored]).at(0),
      ).toContain(copied);
    const review = (
      document: Document,
      id: number,
      decision: "accept" | "reject",
    ) => {
      const result = applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [id],
        decision,
      });
      if (result.isErr()) throw result.error;
      return result.value.document;
    };
    for (const [authored, copied] of aliases) {
      for (const inner of Object.values(REVISION_DECISIONS)) {
        for (const outer of Object.values(REVISION_DECISIONS)) {
          const earlierFirst = review(
            review(reopened, copied, inner),
            grid.id,
            outer,
          );
          const moveFirst = review(
            review(reopened, grid.id, outer),
            authored,
            inner,
          );
          expect(projection(tableOf(earlierFirst))).toEqual(
            projection(tableOf(moveFirst)),
          );
          const xml = serializeTable(tableOf(earlierFirst), serializeParagraph);
          if (authored === 43) {
            expect(xml).toContain(
              inner === REVISION_DECISIONS.ACCEPT
                ? '<w:jc w:val="center"'
                : '<w:jc w:val="right"',
            );
          } else if (authored === 44) {
            expect(xml).toContain(
              inner === REVISION_DECISIONS.ACCEPT
                ? "<w:b/></w:rPr><w:t>clause"
                : "<w:i/></w:rPr><w:t>Prior clause",
            );
          } else if (authored === 45 || authored === 46) {
            const deleted = authored === 45;
            const paraId = deleted ? "00000006" : "00000007";
            expect(xml.includes(`w14:paraId="${paraId}"`)).toBe(
              deleted === (inner === REVISION_DECISIONS.REJECT),
            );
            expect(xml).toContain("Look ");
            expect(xml).toContain("here");
            expect(xml).toContain("now");
          } else {
            const inserted = authored === 41;
            expect(xml.includes(inserted ? "New " : "Old ")).toBe(
              inserted === (inner === REVISION_DECISIONS.ACCEPT),
            );
          }
        }
      }
    }
  },
);

test.each([
  "horizontal",
  "rectangular",
  "retained",
  "horizontal with earlier properties",
  "rectangular with earlier properties",
  "rectangular with an earlier grid",
  "rectangular with earlier cell records",
] as const)(
  "a nested table and closing paragraph survive a tracked merge (%s)",
  (shape) => {
    const rectangular = shape.startsWith("rectangular") || shape === "retained";
    const retained = shape === "retained";
    const priorProperties = shape.endsWith("with earlier properties");
    const priorGrid = shape.endsWith("with an earlier grid");
    const priorCells = shape.endsWith("with earlier cell records");
    let nestedSource: Table = priorProperties ? nestedWithProperties : nested;
    if (priorCells) nestedSource = nestedWithCellRecords;
    if (priorGrid)
      nestedSource = {
        ...nested,
        formatting: {
          gridChange: { id: 44, columns: [700].map(gridColumnOf) },
        },
      };
    const owner = cell(paragraph("00000001", retained ? undefined : "Owner"));
    const other = cell(
      paragraph("00000002", "Before"),
      nestedSource,
      paragraph("00000005"),
    );
    const first = {
      type: "tableRow",
      cells: [
        owner,
        rectangular ? cell(paragraph("00000006")) : other,
        ...(retained ? [cell(paragraph("00000009", "Outside"))] : []),
      ],
    } satisfies Table["rows"][number];
    const table: Table = {
      type: "table",
      columnWidths: [1000, 1400, ...(retained ? [1600] : [])],
      rows: [
        first,
        ...(rectangular
          ? [
              {
                type: "tableRow" as const,
                cells: [
                  cell(paragraph("00000007")),
                  other,
                  ...(retained ? [cell(paragraph("0000000A", "Outside"))] : []),
                ],
              },
            ]
          : []),
      ],
    };
    const ending = paragraph("00000008");
    const withTable = (block: Table): Document => ({
      package: { document: { content: [block, ending] } },
    });
    const original = withTable(table);
    const operation = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      top: 0,
      bottom: rectangular ? 2 : 1,
      left: 0,
      right: 2,
    } as const;
    const intent = { type: "table", operation } as const;
    const ids = createEditorIntentIdAllocator()(original, intent).unwrap();
    const compiled = compileEditorIntent(original, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: ids.revisionId,
          author: "Reviewer",
          date: "2026-11-27T00:00:00Z",
        },
        newIds: ids.newIds,
      },
    }).unwrap();
    const op = compiled.ops.at(0);
    if (op?.type !== DOCUMENT_OP_TYPES.MERGE_CELLS)
      throw new TypeError("Expected a merge operation.");
    const continuations = Number(rectangular);
    expect(op.newBlockIds).toHaveLength(
      continuations + (priorProperties ? 3 : 4),
    );
    const direct = applyDocumentOp(original, {
      ...operation,
      newBlockIds: op.newBlockIds.slice(0, continuations),
    }).unwrap().document;
    const pending = applyDocumentOps(original, compiled.ops).unwrap();
    expect(
      applyDocumentOps(pending.document, pending.inverse).unwrap().document,
    ).toStrictEqual(original);

    const marked = tableOf(pending.document);
    const geometry = marked.formatting?.gridChange?.geometryChange;
    const nestedId =
      geometry?.type === "mergeCells"
        ? geometry.nestedMoves?.at(0)?.rows.at(0)
        : undefined;
    if (nestedId === undefined) throw new Error("Expected a nested row stamp.");
    const xml = serializeTable(marked, serializeParagraph);
    const rowProperties = priorProperties ? "<w:cantSplit/>" : "";
    expect(xml).toContain(`<w:trPr>${rowProperties}<w:ins w:id="${nestedId}"`);
    expect(xml.match(/<w:tbl>/gu)).toHaveLength(3);
    const parsed = parseSavedTable(xml);
    if (priorProperties || priorGrid) {
      const fact = parsed.formatting?.gridChange?.geometryChange;
      const aliases =
        fact?.type === "mergeCells"
          ? fact.nestedMoves?.at(0)?.revisions
          : undefined;
      if (aliases === undefined)
        throw new TypeError("Expected saved property handoffs.");
      expect(aliases.map(([source]) => source)).toEqual(
        priorGrid ? [44] : [41, 42, 43],
      );
      const doc = toProseDoc(withTable(parsed), {
        tableReviewGeometry: "physical",
      });
      for (const [source, temporary] of aliases)
        expect(getTrackedChangeGroupsForIds(doc, [source]).at(0)).toEqual([
          source,
          temporary,
        ]);

      const earlierTable = aliases.at(0);
      if (earlierTable === undefined)
        throw new TypeError("Expected the table property handoff.");
      const reviewed = applyDocumentOp(withTable(parsed), {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [earlierTable[1]],
        decision: REVISION_DECISIONS.REJECT,
      }).unwrap().document;
      const existing = tableOf(reviewed);
      const nestedTables = existing.rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) =>
          content.filter((block) => block.type === "table"),
        ),
      );
      expect(nestedTables).toHaveLength(2);
      if (priorGrid) {
        expect(nestedTables.map(({ columnWidths }) => columnWidths)).toEqual([
          [700],
          [700],
        ]);
        expect(
          nestedTables.every(
            ({ formatting }) => formatting?.gridChange === undefined,
          ),
        ).toBe(true);
      } else {
        expect(
          nestedTables.map(({ formatting }) => formatting?.justification),
        ).toEqual(["right", "right"]);
        expect(
          nestedTables.every(
            ({ propertyChanges }) => propertyChanges === undefined,
          ),
        ).toBe(true);
      }
      expect(existing.formatting?.gridChange?.geometryChange).toBeDefined();
    }
    if (priorCells) {
      const fact = parsed.formatting?.gridChange?.geometryChange;
      const aliases =
        fact?.type === "mergeCells"
          ? fact.nestedMoves?.at(0)?.revisions
          : undefined;
      if (aliases?.length !== 3)
        throw new TypeError("Expected the cell revision handoffs.");
      const [deletion, formatting, previous] = aliases;
      if (
        deletion === undefined ||
        formatting === undefined ||
        previous === undefined
      )
        throw new TypeError("Expected all cell revision handoffs.");
      expect(deletion[0]).toBe(44);
      expect(formatting[0]).toBe(45);
      expect(previous[0]).toBe(46);
      expect(xml).toMatch(
        new RegExp(
          `<w:tcPrChange w:id="${formatting[1]}"[^>]*><w:tcPr>.*?<w:cellIns w:id="${previous[1]}"`,
          "u",
        ),
      );
      const doc = toProseDoc(withTable(parsed), {
        tableReviewGeometry: "physical",
      });
      expect(getTrackedChangeGroupsForIds(doc, [44]).at(0)).toEqual([
        ...deletion,
      ]);
      const descriptor = {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
      } as const;
      const accepted = applyDocumentOp(withTable(parsed), {
        ...descriptor,
        revisionIds: [deletion[1]],
        decision: REVISION_DECISIONS.ACCEPT,
      }).unwrap();
      expect(
        applyDocumentOps(accepted.document, accepted.inverse).unwrap().document,
      ).toStrictEqual(withTable(parsed));
      const saved = parseSavedTable(
        serializeTable(tableOf(accepted.document), serializeParagraph),
      );
      const pendingGeometry = saved.formatting?.gridChange?.geometryChange;
      const remainingAliases =
        pendingGeometry?.type === "mergeCells"
          ? pendingGeometry.nestedMoves?.at(0)?.revisions
          : undefined;
      expect(remainingAliases).toEqual([formatting, previous]);
      const rejected = applyDocumentOp(withTable(saved), {
        ...descriptor,
        revisionIds: [formatting[1]],
        decision: REVISION_DECISIONS.REJECT,
      }).unwrap().document;
      const nestedTables = tableOf(rejected).rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) =>
          content.filter((block) => block.type === "table"),
        ),
      );
      expect(nestedTables).toHaveLength(2);
      const revived: number[] = [];
      for (const item of nestedTables) {
        expect(item.rows.at(0)?.cells).toHaveLength(1);
        const retainedCell = item.rows.at(0)?.cells.at(0);
        expect(retainedCell?.formatting?.width).toEqual({
          type: "dxa",
          value: 1000,
        });
        expect(retainedCell?.propertyChanges).toBeUndefined();
        if (retainedCell?.structuralChange?.type === "tableCellInsertion")
          revived.push(retainedCell.structuralChange.info.id);
      }
      expect(revived.sort((left, right) => left - right)).toEqual(
        [...previous].sort((left, right) => left - right),
      );
      const reopenedRevival = withTable(
        parseSavedTable(serializeTable(tableOf(rejected), serializeParagraph)),
      );
      const afterEarlierReview = applyDocumentOp(reopenedRevival, {
        ...descriptor,
        revisionIds: [previous[1]],
        decision: REVISION_DECISIONS.ACCEPT,
      }).unwrap().document;
      const withoutCell = applyDocumentOp(original, {
        ...descriptor,
        revisionIds: [44],
        decision: REVISION_DECISIONS.ACCEPT,
      }).unwrap().document;
      const revivedSource = applyDocumentOp(withoutCell, {
        ...descriptor,
        revisionIds: [45],
        decision: REVISION_DECISIONS.REJECT,
      }).unwrap().document;
      const reviewedSource = applyDocumentOp(revivedSource, {
        ...descriptor,
        revisionIds: [46],
        decision: REVISION_DECISIONS.ACCEPT,
      }).unwrap().document;
      const reviewedDirect = applyDocumentOp(reviewedSource, {
        ...operation,
        newBlockIds: op.newBlockIds.slice(0, continuations),
      }).unwrap().document;
      for (const decision of [
        REVISION_DECISIONS.ACCEPT,
        REVISION_DECISIONS.REJECT,
      ]) {
        const completed = applyDocumentOp(afterEarlierReview, {
          ...descriptor,
          revisionIds: [nestedId],
          decision,
        }).unwrap().document;
        const expected =
          decision === REVISION_DECISIONS.ACCEPT
            ? reviewedDirect
            : reviewedSource;
        expect(projection(tableOf(completed))).toEqual(
          projection(tableOf(expected)),
        );
      }
    }

    for (const decision of [
      REVISION_DECISIONS.ACCEPT,
      REVISION_DECISIONS.REJECT,
    ]) {
      const expected =
        decision === REVISION_DECISIONS.ACCEPT ? direct : original;
      const resolve = (document: Document) =>
        applyDocumentOp(document, {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: [nestedId],
          decision,
        }).unwrap();
      const result = resolve(pending.document);
      expect(result.document).toStrictEqual(expected);
      expect(
        applyDocumentOps(result.document, result.inverse).unwrap().document,
      ).toStrictEqual(pending.document);
      expect(
        projection(tableOf(resolve(withTable(parsed)).document)),
      ).toStrictEqual(projection(tableOf(expected)));
    }

    const mismatched = structuredClone(parsed);
    const grid = mismatched.formatting?.gridChange;
    const history = grid?.geometryChange;
    const nestedMove =
      history?.type === "mergeCells" ? history.nestedMoves?.at(0) : undefined;
    if (
      grid === undefined ||
      history?.type !== "mergeCells" ||
      nestedMove === undefined
    )
      throw new Error("Expected a saved nested move.");
    const foreignId = 60_000;
    grid.geometryChange = {
      ...history,
      nestedMoves: [{ ...nestedMove, rows: [foreignId, ...nestedMove.rows] }],
    };
    const foreign: Table = {
      type: "table",
      rows: [{ type: "tableRow", cells: [cell(paragraph("000000BB"))] }],
      formatting: {
        gridChange: { id: foreignId, columns: [500].map(gridColumnOf) },
      },
      columnWidths: [600],
    };
    const withPeer = withTable(mismatched);
    withPeer.package.document.content.splice(1, 0, foreign);
    const review = {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      decision: REVISION_DECISIONS.ACCEPT,
    } as const;
    const isolated = applyDocumentOp(withPeer, {
      ...review,
      revisionIds: [foreignId],
    }).unwrap().document;
    expect(tableOf(isolated)).toStrictEqual(mismatched);
    const reviewedForeign = isolated.package.document.content.at(1);
    if (reviewedForeign?.type !== "table")
      throw new Error("Expected a peer table.");
    expect(reviewedForeign.formatting?.gridChange).toBeUndefined();
    const stale = applyDocumentOp(withPeer, {
      ...review,
      revisionIds: [grid.id],
    });
    expect(stale.isErr() && stale.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );

    const [firstPair, secondPair] = nestedMove.paragraphs;
    if (firstPair === undefined)
      throw new Error("Expected a nested paragraph pair.");
    grid.geometryChange = {
      ...history,
      nestedMoves: [
        {
          ...nestedMove,
          paragraphs:
            secondPair === undefined
              ? [[firstPair[0], "000000BB"]]
              : [
                  [firstPair[0], secondPair[1]],
                  [secondPair[0], firstPair[1]],
                ],
        },
      ],
    };
    const crossed = applyDocumentOp(withPeer, {
      ...review,
      revisionIds: [grid.id],
    });
    expect(crossed.isErr() && crossed.error.reason).toBe(
      DOCUMENT_OP_REFUSAL_REASONS.STALE,
    );
  },
);

test.each([
  "some rows",
  "every row",
  "all deleted rows",
  "omitted row",
  "fully omitted rows",
  "every omitted row marked",
  "every omitted row deleted",
] as const)(
  "earlier nested row revisions remain independent when a merge moves %s",
  (coverage) => {
    const allOmittedAndMarked =
      coverage === "every omitted row marked" ||
      coverage === "every omitted row deleted";
    const allDeleted =
      coverage === "all deleted rows" ||
      coverage === "every omitted row deleted";
    const sourceRows = nested.rows.map((row, index) => {
      const omitted =
        coverage === "fully omitted rows" ||
        allOmittedAndMarked ||
        (coverage === "omitted row" && index === 1);
      const sourceRow = omitted
        ? { ...row, cells: [], formatting: { gridBefore: 1 } }
        : row;
      if (
        index === 1 &&
        !allOmittedAndMarked &&
        (omitted || coverage === "some rows")
      )
        return sourceRow;
      const cells =
        coverage === "every row" && index === 0
          ? [
              cell(
                {
                  type: "table",
                  rows: [
                    {
                      type: "tableRow",
                      cells: [cell(paragraph("00000007", "Deeper"))],
                    },
                  ],
                },
                paragraph("00000003", "Nested 1"),
              ),
            ]
          : sourceRow.cells;
      return {
        ...sourceRow,
        cells,
        structuralChange: {
          type:
            index === 0 || allDeleted
              ? "tableRowDeletion"
              : "tableRowInsertion",
          info: { id: 51 + index, author: "Earlier" },
        },
      };
    }) satisfies Table["rows"];
    const start = paragraph("00000001", "Owner");
    const end = paragraph("00000005");
    const originalTable = {
      type: "table",
      columnWidths: [1000, 1400],
      rows: [
        {
          type: "tableRow",
          cells: [cell(start), cell({ ...nested, rows: sourceRows }, end)],
        },
      ],
    } satisfies Table;
    const withTable = (table: Table): Document => ({
      package: { document: { content: [table, paragraph("00000006")] } },
    });
    const original = withTable(originalTable);
    const operation = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
    } as const;
    const intent = { type: "table", operation } as const;
    const ids = createEditorIntentIdAllocator()(original, intent).unwrap();
    const compiled = compileEditorIntent(original, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: ids.revisionId,
          author: "Reviewer",
          date: "2026-11-27T00:00:00Z",
        },
        newIds: ids.newIds,
      },
    }).unwrap();
    const pending = applyDocumentOps(original, compiled.ops).unwrap();
    expect(
      applyDocumentOps(pending.document, pending.inverse).unwrap().document,
    ).toStrictEqual(original);
    const xml = serializeTable(tableOf(pending.document), serializeParagraph);
    const parsed = parseSavedTable(xml);
    const grid = parsed.formatting?.gridChange;
    const move =
      grid?.geometryChange?.type === "mergeCells"
        ? grid.geometryChange.nestedMoves?.at(0)
        : undefined;
    const aliases = move?.revisions;
    if (grid === undefined || aliases === undefined)
      throw new TypeError("Expected saved row handoffs.");
    expect(aliases.map(([source]) => source)).toEqual(
      coverage === "every row" || allDeleted || allOmittedAndMarked
        ? [51, 52]
        : [51],
    );
    const reopened = withTable(parsed);
    const doc = toProseDoc(reopened, { tableReviewGeometry: "physical" });
    for (const [source, temporary] of aliases) {
      const mark = source === 51 || allDeleted ? "del" : "ins";
      expect(xml).toMatch(
        new RegExp(
          `<w:trPr>(?:<w:gridBefore[^>]*\\/>)?<w:${mark} w:id="${temporary}"`,
          "u",
        ),
      );
      expect(getTrackedChangeGroupsForIds(doc, [source]).at(0)).toEqual([
        source,
        temporary,
      ]);
    }
    const originalIds = aliases.map(([source]) => source);
    const temporaryIds = aliases.map(([, temporary]) => temporary);
    const resolve = (
      document: Document,
      revisionIds: number[],
      decision: "accept" | "reject",
    ): Document =>
      applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds,
        decision,
      }).unwrap().document;
    const reopen = (document: Document): Document =>
      withTable(
        parseSavedTable(serializeTable(tableOf(document), serializeParagraph)),
      );
    const direct = applyDocumentOp(original, {
      ...operation,
      newBlockIds: [],
    }).unwrap().document;
    expect(
      resolve(pending.document, [grid.id], REVISION_DECISIONS.ACCEPT),
    ).toStrictEqual(direct);
    expect(
      resolve(pending.document, [grid.id], REVISION_DECISIONS.REJECT),
    ).toStrictEqual(original);
    if (allOmittedAndMarked) {
      const anchors = move?.omittedTable;
      if (move === undefined || anchors === undefined)
        throw new TypeError("Expected two native table property anchors.");
      expect(getTrackedChangeGroupsForIds(doc, [...anchors])).toHaveLength(1);
      for (const anchor of anchors) {
        expect(getTrackedChangeGroupsForIds(doc, [anchor]).at(0)).toContain(
          grid.id,
        );
        expect(xml).toContain(`<w:tblPrChange w:id="${anchor}"`);
        expect(
          projection(
            tableOf(resolve(reopened, [anchor], REVISION_DECISIONS.ACCEPT)),
          ),
        ).toStrictEqual(projection(tableOf(direct)));
      }
      const changed = structuredClone(reopened);
      const changedGrid = tableOf(changed).formatting?.gridChange;
      const geometry = changedGrid?.geometryChange;
      if (geometry?.type !== "mergeCells" || changedGrid === undefined)
        throw new TypeError("Expected saved merge geometry.");
      changedGrid.geometryChange = {
        ...geometry,
        nestedMoves: [{ ...move, omittedTable: [anchors[1], anchors[0]] }],
      };
      const wrongSide = applyDocumentOp(changed, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [grid.id],
        decision: REVISION_DECISIONS.REJECT,
      });
      expect(wrongSide.isErr() && wrongSide.error.reason).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    }
    for (const rowDecision of [
      REVISION_DECISIONS.ACCEPT,
      REVISION_DECISIONS.REJECT,
    ]) {
      const decidedOriginal = resolve(original, originalIds, rowDecision);
      const earlier = reopen(resolve(reopened, temporaryIds, rowDecision));
      // A move keeps the original closing paragraph even if an independent
      // row decision later removes the entire table that preceded it.
      const decidedDirect = resolve(direct, originalIds, rowDecision);
      for (const mergeDecision of [
        REVISION_DECISIONS.ACCEPT,
        REVISION_DECISIONS.REJECT,
      ]) {
        const expected =
          mergeDecision === REVISION_DECISIONS.ACCEPT
            ? decidedDirect
            : decidedOriginal;
        const first = resolve(earlier, [grid.id], mergeDecision);
        const second = resolve(
          reopen(resolve(reopened, [grid.id], mergeDecision)),
          originalIds,
          rowDecision,
        );
        for (const completed of [first, second])
          expect(projection(tableOf(completed))).toStrictEqual(
            projection(tableOf(expected)),
          );
        if (mergeDecision === rowDecision) {
          const together = resolve(
            reopened,
            [grid.id, ...originalIds],
            rowDecision,
          );
          expect(projection(tableOf(together))).toStrictEqual(
            projection(tableOf(expected)),
          );
        }
      }
    }
  },
);

test.each([
  "deleteColumn",
  "mergeCells",
  "merge with moved words",
  "merge with bookmarked words",
  "merge with a nested move",
  "merge with native cell replacement",
] as const)(
  "a moved nested table keeps its earlier grouped geometry actionable (%s)",
  (kind) => {
    const innermostRevision = 51;
    const carriesBookmark = kind === "merge with bookmarked words";
    const survivor = paragraph(
      "00000007",
      kind === "mergeCells" ? undefined : "Survivor",
    );
    if (carriesBookmark) {
      survivor.content.unshift({
        type: "bookmarkStart",
        id: 80,
        name: "NestedWords",
      });
      survivor.content.push({ type: "bookmarkEnd", id: 80 });
    }
    const inner = {
      type: "table",
      columnWidths: [700, 900],
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              ...cell(paragraph("00000003", "Span")),
              formatting: { gridSpan: 2 },
            },
          ],
        },
        {
          type: "tableRow",
          cells: [
            cell(paragraph("00000004", "Removed")),
            cell(
              ...(kind === "merge with a nested move"
                ? [
                    {
                      type: "table",
                      formatting: { justification: "center" },
                      propertyChanges: [
                        {
                          type: "tablePropertyChange",
                          info: { id: innermostRevision, author: "Earlier" },
                          previousFormatting: { justification: "left" },
                        },
                      ],
                      rows: [
                        {
                          type: "tableRow",
                          cells: [cell(paragraph("00000009", "Innermost"))],
                        },
                      ],
                    } satisfies Table,
                  ]
                : []),
              ...(kind === "merge with moved words"
                ? [paragraph("00000008")]
                : []),
              ...(kind === "merge with native cell replacement"
                ? [
                    {
                      type: "preservedBlock",
                      xml: '<w:altChunk r:id="rIdChunk"/>',
                    } satisfies BlockContent,
                  ]
                : []),
              survivor,
            ),
          ],
        },
      ],
    } satisfies Table;
    const source = {
      type: "table",
      columnWidths: [1000, 1400],
      rows: [
        {
          type: "tableRow",
          cells: [
            cell(paragraph("00000001", "Owner")),
            cell(inner, paragraph("00000005")),
          ],
        },
      ],
    } satisfies Table;
    const withTable = (table: Table): Document => ({
      package: { document: { content: [table, paragraph("00000006")] } },
    });
    const deletion = {
      type: DOCUMENT_OP_TYPES.DELETE_COLUMN,
      story: OP_STORIES.MAIN,
      blockId: "00000003",
      column: 0,
    } as const;
    const merge = {
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      story: OP_STORIES.MAIN,
      blockId: "00000001",
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
    } as const;
    const innerMerge = { ...merge, blockId: "00000004", top: 1, bottom: 2 };
    const suggest = (document: Document, operation: TableIntentOperation) => {
      const intent = { type: "table", operation } as const;
      const { revisionId, newIds } = createEditorIntentIdAllocator()(
        document,
        intent,
      ).unwrap();
      const { ops } = compileEditorIntent(document, {
        intent,
        mode: {
          type: "suggesting",
          revision: {
            id: revisionId,
            author: "Reviewer",
            date: "2026-11-27T00:00:00Z",
          },
          newIds,
        },
      }).unwrap();
      return applyDocumentOps(document, ops).unwrap().document;
    };
    const reopen = (document: Document): Document =>
      withTable(
        parseSavedTable(serializeTable(tableOf(document), serializeParagraph)),
      );
    const resolve = (
      document: Document,
      revisionIds: readonly number[],
      decision: "accept" | "reject",
    ) =>
      applyDocumentOp(document, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [...revisionIds],
        decision,
      }).unwrap().document;
    const nestedTables = (document: Document) =>
      tableOf(document).rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) =>
          content.filter((block) => block.type === "table"),
        ),
      );
    const earlier = suggest(
      withTable(source),
      kind === "deleteColumn" ? deletion : innerMerge,
    );
    const prior = nestedTables(earlier).at(0)?.formatting?.gridChange;
    if (
      prior?.geometryChange?.type !==
      (kind === "deleteColumn" ? kind : "mergeCells")
    )
      throw new TypeError("Expected earlier grid geometry.");
    if (kind === "merge with native cell replacement") {
      expect(prior.geometryChange).toHaveProperty("replacement");
    }

    const moved = suggest(earlier, merge);
    const reopened = reopen(moved);
    const outer = tableOf(reopened).formatting?.gridChange;
    const nestedMove =
      outer?.geometryChange?.type === "mergeCells"
        ? outer.geometryChange.nestedMoves?.at(0)
        : undefined;
    const aliases = nestedMove?.revisions;
    const priorCopy = aliases?.find(([original]) => original === prior.id);
    if (outer === undefined || aliases === undefined || priorCopy === undefined)
      throw new TypeError("Expected grid geometry handoffs.");
    const projectionDoc = toProseDoc(reopened, {
      tableReviewGeometry: "physical",
    });
    expect(
      getTrackedChangeGroupsForIds(projectionDoc, [prior.id]).at(0),
    ).toContain(priorCopy[1]);
    const members = new Map(aliases);
    expect(
      nestedTables(reopened).map(
        ({ formatting }) => formatting?.gridChange?.geometryChange?.revisionIds,
      ),
    ).toEqual(
      expect.arrayContaining([
        prior.geometryChange.revisionIds,
        prior.geometryChange.revisionIds.map((id) => members.get(id)),
      ]),
    );
    const directMerge = (document: Document) =>
      applyDocumentOp(document, {
        ...merge,
        newBlockIds: [],
      }).unwrap().document;
    expect(resolve(moved, [outer.id], REVISION_DECISIONS.ACCEPT)).toStrictEqual(
      directMerge(earlier),
    );
    expect(resolve(moved, [outer.id], REVISION_DECISIONS.REJECT)).toStrictEqual(
      earlier,
    );
    let earlierRevision = priorCopy[1];
    if (kind === "merge with a nested move") {
      const priorMove =
        prior.geometryChange.type === "mergeCells"
          ? prior.geometryChange.nestedMoves?.at(0)
          : undefined;
      const earlierCopy = priorMove?.revisions?.find(
        ([id]) => id === innermostRevision,
      );
      const latestCopy =
        earlierCopy === undefined ? undefined : members.get(earlierCopy[1]);
      if (latestCopy === undefined)
        throw new TypeError("Expected the innermost revision's copied record.");
      for (const decision of [
        REVISION_DECISIONS.ACCEPT,
        REVISION_DECISIONS.REJECT,
      ]) {
        const settled = reopen(resolve(reopened, [latestCopy], decision));
        const innerCopies = nestedTables(settled).flatMap((item) =>
          item.rows.flatMap(({ cells }) =>
            cells.flatMap(({ content }) =>
              content.filter((block) => block.type === "table"),
            ),
          ),
        );
        expect(innerCopies).toHaveLength(4);
        for (const table of innerCopies) {
          expect(table.propertyChanges).toBeUndefined();
          expect(table.formatting?.justification).toBe(
            decision === REVISION_DECISIONS.ACCEPT ? "center" : "left",
          );
        }
      }
    }
    if (kind === "merge with moved words" || carriesBookmark) {
      const ranges = nestedMove?.moveRanges?.at(0);
      if (nestedMove === undefined || ranges === undefined)
        throw new TypeError("Expected tracked paragraph range handoffs.");
      if (carriesBookmark) expect(nestedMove.bookmarks).toHaveLength(2);
      const [authored, temporary] = ranges;
      expect(
        new Set([
          authored.fromRange,
          authored.toRange,
          temporary.fromRange,
          temporary.toRange,
        ]).size,
      ).toBe(4);
      expect(authored.name).not.toBe(temporary.name);
      const nativeMove =
        prior.geometryChange.type === "mergeCells"
          ? prior.geometryChange.moves?.find((item) => item.kind !== "empty")
          : undefined;
      const copiedRevision =
        nativeMove === undefined
          ? undefined
          : members.get(nativeMove.fromRevision);
      if (copiedRevision === undefined)
        throw new TypeError("Expected a copied move-from revision.");
      earlierRevision = copiedRevision;
      const changed = structuredClone(reopened);
      const grid = tableOf(changed).formatting?.gridChange;
      const geometry = grid?.geometryChange;
      if (grid === undefined || geometry?.type !== "mergeCells")
        throw new TypeError("Expected enclosing merge geometry.");
      grid.geometryChange = {
        ...geometry,
        nestedMoves: [
          {
            ...nestedMove,
            moveRanges: [[{ ...authored, name: "PeerMove" }, temporary]],
          },
        ],
      };
      const wrongName = applyDocumentOp(changed, {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [outer.id],
        decision: REVISION_DECISIONS.ACCEPT,
      });
      expect(wrongName.isErr() && wrongName.error.reason).toBe(
        DOCUMENT_OP_REFUSAL_REASONS.STALE,
      );
    }
    for (const decision of [
      REVISION_DECISIONS.ACCEPT,
      REVISION_DECISIONS.REJECT,
    ]) {
      const reviewed = reopen(resolve(reopened, [earlierRevision], decision));
      const expected = resolve(earlier, [prior.id], decision);
      const widths = nestedTables(expected).at(0)?.columnWidths;
      expect(nestedTables(reviewed)).toHaveLength(2);
      for (const table of nestedTables(reviewed)) {
        expect(table.formatting?.gridChange).toBeUndefined();
        expect(table.columnWidths).toEqual(widths);
      }
      const kept = resolve(reviewed, [outer.id], REVISION_DECISIONS.ACCEPT);
      const restored = resolve(reviewed, [outer.id], REVISION_DECISIONS.REJECT);
      expect(projection(tableOf(kept))).toEqual(
        projection(tableOf(directMerge(expected))),
      );
      expect(projection(tableOf(restored))).toEqual(
        projection(tableOf(expected)),
      );
      for (const placement of [
        REVISION_DECISIONS.ACCEPT,
        REVISION_DECISIONS.REJECT,
      ]) {
        const first = reopen(resolve(reopened, [outer.id], placement));
        const completed = resolve(first, [prior.id], decision);
        expect(projection(tableOf(completed))).toEqual(
          projection(
            tableOf(
              placement === REVISION_DECISIONS.ACCEPT
                ? directMerge(expected)
                : expected,
            ),
          ),
        );
      }
      const together = resolve(reopened, [outer.id, prior.id], decision);
      expect(projection(tableOf(together))).toEqual(
        projection(
          tableOf(
            decision === REVISION_DECISIONS.ACCEPT
              ? directMerge(expected)
              : expected,
          ),
        ),
      );
    }
  },
);

test("a moved nested table keeps an earlier native inline move independently reviewable", () => {
  // ISO/IEC 29500-1 §17.13.5.24 and §17.13.5.28 link the two named ranges.
  const from =
    '<w:moveFromRangeStart w:id="20" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveFrom w:id="21" w:author="Prior"><w:r><w:delText>Moved phrase</w:delText></w:r></w:moveFrom>' +
    '<w:moveFromRangeEnd w:id="20"/>';
  const to =
    '<w:moveToRangeStart w:id="22" w:name="Earlier" w:author="Prior"/>' +
    '<w:moveTo w:id="23" w:author="Prior"><w:r><w:t>Moved phrase</w:t></w:r></w:moveTo>' +
    '<w:moveToRangeEnd w:id="22"/>';
  const imported = parseSavedTable(
    '<w:tbl><w:tr><w:tc><w:p w14:paraId="00000007">' +
      "<w:r><w:t>Source: </w:t></w:r>" +
      from +
      '</w:p></w:tc><w:tc><w:p w14:paraId="00000008">' +
      to +
      "</w:p></w:tc></w:tr></w:tbl>",
  );
  const withTable = (table: Table): Document => ({
    package: { document: { content: [table, paragraph("00000003")] } },
  });
  const original = withTable({
    type: "table",
    columnWidths: [1000, 1400],
    rows: [
      {
        type: "tableRow",
        cells: [
          cell(paragraph("00000001", "Owner")),
          cell(imported, paragraph("00000002")),
        ],
      },
    ],
  });
  const operation = {
    type: DOCUMENT_OP_TYPES.MERGE_CELLS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    top: 0,
    bottom: 1,
    left: 0,
    right: 2,
  } as const;
  const intent = { type: "table", operation } as const;
  const { revisionId, newIds } = createEditorIntentIdAllocator()(
    original,
    intent,
  ).unwrap();
  const { ops } = compileEditorIntent(original, {
    intent,
    mode: {
      type: "suggesting",
      revision: {
        id: revisionId,
        author: "Reviewer",
        date: "2026-11-27T00:00:00Z",
      },
      newIds,
    },
  }).unwrap();
  const pending = applyDocumentOps(original, ops).unwrap();
  expect(
    applyDocumentOps(pending.document, pending.inverse).unwrap().document,
  ).toStrictEqual(original);
  const reopen = (document: Document) =>
    withTable(
      parseSavedTable(serializeTable(tableOf(document), serializeParagraph)),
    );
  const opened = reopen(pending.document);
  const grid = tableOf(opened).formatting?.gridChange;
  const copy =
    grid?.geometryChange?.type === "mergeCells"
      ? grid.geometryChange.nestedMoves
          ?.at(0)
          ?.revisions?.find(([id]) => id === 21)?.[1]
      : undefined;
  if (grid === undefined || copy === undefined)
    throw new TypeError("Expected the native inline move in the nested copy.");
  expect(
    getTrackedChangeGroupsForIds(
      toProseDoc(opened, { tableReviewGeometry: "physical" }),
      [21],
    ).at(0),
  ).toContain(copy);
  const resolve = (
    document: Document,
    revisionIds: number[],
    decision: RevisionDecision,
  ) =>
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds,
      decision,
    }).unwrap().document;
  const direct = applyDocumentOp(original, {
    ...operation,
    newBlockIds: [],
  }).unwrap().document;
  for (const outer of Object.values(REVISION_DECISIONS)) {
    for (const earlier of Object.values(REVISION_DECISIONS)) {
      const expected = resolve(
        outer === REVISION_DECISIONS.ACCEPT ? direct : original,
        [21, 23],
        earlier,
      );
      for (const decided of [
        resolve(reopen(resolve(opened, [copy], earlier)), [grid.id], outer),
        resolve(reopen(resolve(opened, [grid.id], outer)), [21, 23], earlier),
      ])
        expect(projection(tableOf(decided))).toStrictEqual(
          projection(tableOf(expected)),
        );
    }
  }
});

test("a moved nested table keeps the formatting identity handed off by an earlier cut", () => {
  const marked: Paragraph = {
    ...paragraph("00000003"),
    content: [
      {
        type: "run",
        content: [{ type: "text", text: "abc" }],
        formatting: { italic: true },
        propertyChanges: [
          {
            type: "runPropertyChange",
            info: { id: 10, author: "Earlier" },
            previousFormatting: { italic: false },
            boundaryJoins: [],
          },
        ],
      },
    ],
  };
  const table: Table = {
    type: "table",
    columnWidths: [1000, 1400],
    rows: [
      {
        type: "tableRow",
        cells: [
          cell(paragraph("00000001", "Owner")),
          cell(
            {
              type: "table",
              rows: [{ type: "tableRow", cells: [cell(marked)] }],
            },
            paragraph("00000002"),
          ),
        ],
      },
    ],
  };
  const open = (value: Table): Document => ({
    package: { document: { content: [value, paragraph("00000004")] } },
  });
  const suggest = (document: Document, intent: EditorIntent) => {
    const { revisionId, newIds } = createEditorIntentIdAllocator()(
      document,
      intent,
    ).unwrap();
    const { ops } = compileEditorIntent(document, {
      intent,
      mode: {
        type: "suggesting",
        revision: {
          id: revisionId,
          author: "Reviewer",
          date: "2026-11-27T00:00:00Z",
        },
        newIds,
      },
    }).unwrap();
    return applyDocumentOps(document, ops).unwrap().document;
  };
  const start = { story: OP_STORIES.MAIN, blockId: "00000003", offset: 0 };
  const original = suggest(open(table), {
    type: "replaceText",
    from: start,
    to: { ...start, offset: 1 },
    text: "",
  });
  const markedParagraph = (document: Document, blockId = "00000003") =>
    tableOf(document)
      .rows.flatMap(({ cells }) =>
        cells.flatMap(({ content }) =>
          content.flatMap((block) =>
            block.type === "table"
              ? block.rows.flatMap((row) =>
                  row.cells.flatMap((child) => child.content),
                )
              : [],
          ),
        ),
      )
      .filter((block) => block.type === "paragraph")
      .find((block) => block.paraId === blockId);
  const cut = markedParagraph(original)?.content.find(
    (node) => node.type === "deletion",
  );
  const identity = cut?.resolutionJoins?.retainedAfter?.at(0);
  if (cut === undefined || identity === undefined)
    throw new TypeError(
      "Expected the format identity on the cut source prefix.",
    );
  expect(identity.source).toEqual([{ space: "revision", id: 10 }]);
  const operation = {
    type: DOCUMENT_OP_TYPES.MERGE_CELLS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    top: 0,
    bottom: 1,
    left: 0,
    right: 2,
  } as const;
  const reopen = (document: Document) =>
    open(
      parseSavedTable(serializeTable(tableOf(document), serializeParagraph)),
    );
  const pending = reopen(suggest(original, { type: "table", operation }));
  const grid = tableOf(pending).formatting?.gridChange;
  const geometry =
    grid?.geometryChange?.type === "mergeCells"
      ? grid.geometryChange.nestedMoves?.at(0)
      : undefined;
  const aliases = new Map(geometry?.revisions ?? []);
  const copy = aliases.get(cut.info.id);
  const copiedParagraphId = geometry?.paragraphs
    .find(([id]) => id === "00000003")
    ?.at(1);
  if (
    copy === undefined ||
    grid === undefined ||
    copiedParagraphId === undefined
  )
    throw new TypeError("Expected the copied earlier cut.");
  const copyCut = markedParagraph(pending, copiedParagraphId)?.content.find(
    (node) => node.type === "deletion",
  );
  const copyIdentity = copyCut?.resolutionJoins?.retainedAfter?.at(0);
  const copiedIds = (slots: typeof identity.source) =>
    slots.map(({ id }) => {
      const alias = aliases.get(id);
      if (alias === undefined)
        throw new TypeError("Expected a copied revision.");
      return alias;
    });
  expect(copyIdentity?.source.map(({ id }) => id)).toEqual(
    copiedIds(identity.source),
  );
  expect(copyIdentity?.target.map(({ id }) => id)).toEqual(
    copiedIds(identity.target),
  );
  const resolve = (
    document: Document,
    id: number,
    decision: RevisionDecision,
  ) =>
    applyDocumentOp(document, {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [id],
      decision,
    }).unwrap().document;
  for (const inner of Object.values(REVISION_DECISIONS)) {
    for (const outer of Object.values(REVISION_DECISIONS)) {
      const early = resolve(
        reopen(resolve(pending, copy, inner)),
        grid.id,
        outer,
      );
      const late = resolve(
        reopen(resolve(pending, grid.id, outer)),
        cut.info.id,
        inner,
      );
      expect(projection(tableOf(early))).toStrictEqual(
        projection(tableOf(late)),
      );
      if (inner === REVISION_DECISIONS.ACCEPT)
        expect(markedParagraph(early)?.content.at(0)).toMatchObject({
          type: "run",
          content: [{ type: "text", text: "bc" }],
          propertyChanges: [{ info: { id: 10 } }],
        });
    }
  }
});

test("a merge refuses before creating an unwriteable nested-table review record", () => {
  const destinationId = (index: number) =>
    (0x4000 + index).toString(16).padStart(8, "0");
  const nestedTable: Table = {
    type: "table",
    rows: [
      {
        type: "tableRow",
        cells: [
          cell(
            ...Array.from({ length: 1600 }, (_, index) =>
              paragraph(destinationId(index)),
            ),
          ),
        ],
      },
    ],
  };
  const original = {
    package: {
      document: {
        content: [
          {
            type: "table",
            rows: [
              {
                type: "tableRow",
                cells: [
                  cell(paragraph("00000001", "A")),
                  cell(nestedTable, paragraph("00000002")),
                ],
              },
            ],
          },
          paragraph("00000003"),
        ],
      },
    },
  } satisfies Document;
  const result = applyDocumentOp(original, {
    type: DOCUMENT_OP_TYPES.MERGE_CELLS,
    story: OP_STORIES.MAIN,
    blockId: "00000001",
    top: 0,
    bottom: 1,
    left: 0,
    right: 2,
    newBlockIds: Array.from({ length: 1601 }, (_, index) =>
      destinationId(0x800 + index),
    ),
    revision: { id: 100, author: "Reviewer", date: "2026-11-27T00:00:00Z" },
    newIds: { revision: [101, 102, 103, 104, 105, 106, 107] },
  });
  expect(result.isErr()).toBe(true);
  if (result.isOk()) throw new Error("Expected a size refusal.");
  expect(result.error.reason).toBe(
    DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
  );
  expect(result.error.message).toContain("exceeds the saved history limit");
});
