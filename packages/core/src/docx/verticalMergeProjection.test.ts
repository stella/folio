import { expect, test } from "bun:test";

import { parseTable } from "./tableParser";
import { calculateRowSpans } from "./verticalMergeProjection";
import { parseXmlDocument } from "./xmlParser";

const mergedTable = (payload: string) => {
  const rows = ["restart", "continue", "continue"].map((kind) => {
    const cell = `<w:tc><w:tcPr><w:vMerge w:val="${kind}"/></w:tcPr>
      <w:p>${kind === "restart" ? "<w:r><w:t>Title</w:t></w:r>" : payload}</w:p></w:tc>`;
    return `<w:tr>${cell}${cell}<w:tc><w:p><w:r><w:t>Side</w:t></w:r></w:p></w:tc></w:tr>`;
  });
  const root = parseXmlDocument(
    `<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${rows.join("")}</w:tbl>`,
  );
  const table = root && parseTable(root, null, null, null, null, null);
  if (!table) throw new TypeError("Expected a parsed table");
  return table;
};

test("empty text placeholders retain adjacent vertical merges and continuation metadata", () => {
  const table = mergedTable('<w:r><w:t xml:space="preserve"></w:t></w:r>');
  const spans = calculateRowSpans(table);
  for (const column of [0, 1]) {
    expect(spans.get(`0-${column}`)).toEqual({
      rowSpan: 3,
      skip: false,
      continuationCells: table.rows.slice(1).map((row) => {
        const cell = row.cells.at(column);
        if (!cell) throw new TypeError("Expected a continuation cell");
        return cell;
      }),
    });
    for (const row of [1, 2]) {
      expect(spans.get(`${row}-${column}`)?.skip).toBe(true);
    }
  }
});

for (const [name, payload] of Object.entries({
  space: '<w:r><w:t xml:space="preserve"> </w:t></w:r>',
  text: "<w:r><w:t>Value</w:t></w:r>",
  break: "<w:r><w:br/></w:r>",
  bookmark:
    '<w:bookmarkStart w:id="1" w:name="point"/><w:bookmarkEnd w:id="1"/>',
})) {
  test(`keeps a continuation containing a ${name} visible`, () => {
    const spans = calculateRowSpans(mergedTable(payload));
    expect(spans.get("0-0")?.rowSpan).toBe(1);
    expect(spans.get("1-0")?.skip).toBe(false);
  });
}
