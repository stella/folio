import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { parseTable } from "./tableParser";
import { calculateRowSpans } from "./verticalMergeProjection";
import { parseXmlDocument } from "./xmlParser";

const MERGE_KINDS = ["restart", "continue", "none"] as const;

type CellSpec = {
  readonly span: number;
  readonly merge: (typeof MERGE_KINDS)[number];
};
type RowSpec = {
  readonly gridBefore: number;
  readonly cells: readonly CellSpec[];
};

const rowArbitrary = fc.record({
  gridBefore: fc.integer({ min: 0, max: 2 }),
  cells: fc.array(
    fc.record({
      span: fc.integer({ min: 1, max: 2 }),
      merge: fc.constantFrom(...MERGE_KINDS),
    }),
    { minLength: 1, maxLength: 3 },
  ),
});

const cellXml = ({ span, merge }: CellSpec): string => {
  const properties = [
    span > 1 ? `<w:gridSpan w:val="${String(span)}"/>` : "",
    merge === "none" ? "" : `<w:vMerge w:val="${merge}"/>`,
  ].join("");
  return `<w:tc><w:tcPr>${properties}</w:tcPr><w:p/></w:tc>`;
};

const rowXml = ({ gridBefore, cells }: RowSpec): string =>
  `<w:tr>${gridBefore > 0 ? `<w:trPr><w:gridBefore w:val="${String(gridBefore)}"/></w:trPr>` : ""}${cells.map(cellXml).join("")}</w:tr>`;

const parse = (rows: readonly RowSpec[]) => {
  const root = parseXmlDocument(
    `<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${rows.map(rowXml).join("")}</w:tbl>`,
  );
  const table = root && parseTable(root, null, null, null, null, null);
  if (!table) throw new TypeError("Expected a parsed table");
  return table;
};

/** The grid column each cell of a row starts at. */
const cellStarts = ({ gridBefore, cells }: RowSpec): number[] => {
  let column = gridBefore;
  return cells.map(({ span }) => {
    const start = column;
    column += span;
    return start;
  });
};

test(
  "a merge covers a row only through a continuation at its column",
  async () => {
    await assertProperty(
      fc.property(
        fc.array(rowArbitrary, { minLength: 2, maxLength: 5 }),
        (rows) => {
          const spans = calculateRowSpans(parse(rows));
          for (const [rowIndex, row] of rows.entries()) {
            for (const column of cellStarts(row)) {
              const rowSpan =
                spans.get(`${String(rowIndex)}-${String(column)}`)?.rowSpan ??
                1;
              for (
                let covered = rowIndex + 1;
                covered < rowIndex + rowSpan;
                covered++
              ) {
                const coveredRow = rows[covered];
                const at = coveredRow
                  ? cellStarts(coveredRow).indexOf(column)
                  : -1;
                expect(at).toBeGreaterThanOrEqual(0);
                expect(coveredRow?.cells[at]?.merge).toBe("continue");
                expect(
                  spans.get(`${String(covered)}-${String(column)}`)?.skip,
                ).toBe(true);
              }
            }
          }
        },
      ),
      { id: "vertical merge rows continue at the merge column", numRuns: 300 },
    );
  },
  propertyTestTimeout(5_000),
);
