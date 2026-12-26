import { panic } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import type { ArbitraryValue } from "../../../../../test/arbitraryValue";
import { checkCoverageSample } from "../../../../../test/property-coverage";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Document, Table, TableRow } from "../../model/document";
import { applyDocumentOps } from "../apply";
import {
  allocateEditorIntentIds,
  compileEditorIntent,
  type TableIntentOperation,
} from "../editorIntent";
import {
  suggestionOwnersInStory,
  suggestionRevisionIds,
  withoutPendingSuggestions,
} from "../suggestions";
import { DOCUMENT_OP_TYPES, OP_STORIES, REVISION_DECISIONS } from "../types";

setDefaultTimeout(propertyTestTimeout(60_000));

const WIDTH = 4;
const COLUMN_WIDTH = 900;

/** A row's cell spans, the columns it skips before them, and how it ends. */
const rowShape = fc.record({
  before: fc.integer({ min: 0, max: 1 }),
  spans: fc.array(fc.integer({ min: 1, max: 2 }), {
    minLength: 1,
    maxLength: WIDTH,
  }),
  /** Whether the columns after the cells are stated or left to the grid. */
  ending: fc.constantFrom("stated" as const, "early" as const),
});
type RowShape = ArbitraryValue<typeof rowShape>;

const tableDocument = (shapes: readonly RowShape[]): Document => {
  let next = 0x100;
  const row = ({ before, spans, ending }: RowShape): TableRow => {
    const cells: TableRow["cells"] = [];
    let end = before;
    for (const span of spans) {
      if (end + span > WIDTH) break;
      end += span;
      cells.push({
        type: "tableCell",
        ...(span === 1 ? {} : { formatting: { gridSpan: span } }),
        content: [
          {
            type: "paragraph",
            paraId: (next++).toString(16).toUpperCase().padStart(8, "0"),
            content: [],
          },
        ],
      });
    }
    const after = ending === "stated" ? WIDTH - end : 0;
    return {
      type: "tableRow",
      ...(before === 0 && after === 0
        ? {}
        : {
            formatting: {
              ...(before === 0 ? {} : { gridBefore: before }),
              ...(after === 0 ? {} : { gridAfter: after }),
            },
          }),
      cells,
    };
  };
  const table: Table = {
    type: "table",
    formatting: { layout: "fixed" },
    columnWidths: Array.from({ length: WIDTH }, () => COLUMN_WIDTH),
    rows: shapes.map(row),
  };
  return {
    package: {
      document: {
        content: [
          table,
          { type: "paragraph", paraId: "00000001", content: [] },
        ],
      },
    },
  };
};

const OPERATIONS = ["insertColumn", "resizeColumns"] as const;
type Operation = (typeof OPERATIONS)[number];

const operationOf = (
  operation: Operation,
  column: number,
): TableIntentOperation => {
  const address = { story: OP_STORIES.MAIN, blockId: "00000100" };
  switch (operation) {
    case "insertColumn":
      return {
        ...address,
        type: DOCUMENT_OP_TYPES.INSERT_COLUMN,
        column,
        width: COLUMN_WIDTH,
      };
    case "resizeColumns":
      return {
        ...address,
        type: DOCUMENT_OP_TYPES.SET_TABLE_GRID,
        columnWidths: Array.from(
          { length: WIDTH },
          (_, index) => COLUMN_WIDTH + (index === column ? 100 : 0),
        ),
      };
    default:
      return operation satisfies never;
  }
};

const law = (reached: Map<Operation, number>) =>
  fc.property(
    fc.array(rowShape, { minLength: 1, maxLength: 4 }),
    fc.constantFrom(...OPERATIONS),
    fc.integer({ min: 0, max: WIDTH }),
    (shapes, operation, column) => {
      const document = tableDocument(shapes);
      const intent = {
        type: "table",
        operation: operationOf(operation, column),
      } as const;
      const allocation = allocateEditorIntentIds(document, intent).unwrap();
      const compiled = compileEditorIntent(document, {
        intent,
        mode: {
          type: "suggesting",
          revision: {
            id: allocation.revisionId,
            author: "Reviewer",
            date: "2026-12-15T10:00:00Z",
            suggestionId: "proposal",
          },
          newIds: allocation.newIds,
        },
      });
      // The columns of some grids cannot be edited, suggested or not.
      fc.pre(compiled.isOk());
      const suggested = applyDocumentOps(
        document,
        compiled.unwrap().ops,
      ).unwrap().document;
      const table = suggested.package.document.content.at(0);
      const grid =
        table?.type === "table" ? table.formatting?.gridChange : undefined;
      fc.pre(grid !== undefined);
      reached.set(operation, (reached.get(operation) ?? 0) + 1);

      const gridId = grid?.id ?? panic("The suggestion records a grid change.");
      expect(
        suggestionOwnersInStory(suggested, OP_STORIES.MAIN).get(gridId),
      ).toBe("proposal");
      expect(withoutPendingSuggestions(suggested).unwrap()).toEqual(document);
      const rejected = applyDocumentOps(suggested, [
        {
          type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
          story: OP_STORIES.MAIN,
          revisionIds: suggestionRevisionIds(
            suggested,
            OP_STORIES.MAIN,
            "proposal",
          ),
          decision: REVISION_DECISIONS.REJECT,
        },
      ]).unwrap().document;
      expect(rejected).toEqual(document);
    },
  );

test("a pending suggestion leaves the saved table's grid as it was", async () => {
  await assertProperty(law(new Map()), {
    id: "a pending suggestion leaves the saved table's grid as it was",
  });
});

test("the generated grids reach every suggested grid change", async () => {
  const reached = new Map<Operation, number>();
  await checkCoverageSample(law(reached), 200);
  for (const operation of OPERATIONS)
    expect(reached.get(operation) ?? 0).toBeGreaterThan(20);
});
