import { expect, test } from "bun:test";

import type { ParagraphContent } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalHarnessCase,
  saveCanonicalHarnessDocument,
} from "../../../../test/canonicalEditorHarness";
import { buildRawPackage, SECTION } from "../__tests__/documentShapes";
import { parseShapeDocument } from "../__tests__/editorHarness";
import { ensureParaIds } from "../docx/ensureParaIds";
import { tableCellHasMeaningfulContent } from "../docx/verticalMergeProjection";
import { FolioDocxReviewer } from "./headless";

const by = 'w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const insertion = `<w:ins w:id="14" ${by}>${text("X")}</w:ins>`;
const cellRow = (mark: string, body: string) =>
  `<w:tr><w:tc><w:tcPr>${mark}</w:tcPr><w:p>${body}</w:p></w:tc><w:tc><w:p>${text("side")}</w:p></w:tc></w:tr>`;
const record = (index: number, prior = "") =>
  `<w:cellMerge w:id="${String(10 + index)}" ${by} w:vMerge="${index === 0 ? "rest" : "cont"}"${prior}/>`;
const pending = (cells: string[]) =>
  cells.map((body, index) => cellRow(record(index), body)).join("");
const packageWithRows = async (rows: string) => {
  const bytes = await buildRawPackage({
    styles: null,
    body:
      `<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>${rows}</w:tbl>` +
      `<w:p><w:ins w:id="15" ${by}>${text("after")}</w:ins></w:p>` +
      SECTION(),
  });
  return (await ensureParaIds(bytes)).docx;
};

const sample = (content: string, at = 1) =>
  packageWithRows(
    pending([text("A"), at === 1 ? content : "", at === 2 ? content : ""]),
  );
const open = (bytes: Uint8Array) =>
  FolioDocxReviewer.fromBuffer(bytes.slice().buffer);
const readXml = async (bytes: ArrayBuffer) => {
  const xml = await (
    await ZipArchive.read(bytes)
  )
    .entry("word/document.xml")
    ?.text();
  if (!xml) throw new Error("Missing document");
  return xml;
};
const marks = async (bytes: ArrayBuffer) => {
  const xml = await readXml(bytes);
  return [...xml.matchAll(/<w:vMerge\b(?: w:val="(\w+)")?\s*\/>/gu)].map(
    (match) => match[1] ?? "continue",
  );
};
for (const order of ["together", "merge first", "text first", "reject text"]) {
  test("saved vertical spans match visible cells, " + order, async () => {
    const reviewer = await open(await sample(insertion));
    if (order === "merge first") {
      for (const change of reviewer
        .getChanges()
        .filter((c) => c.type === "cellMerged")) {
        if (reviewer.getChanges().some((c) => c.id === change.id))
          expect(reviewer.acceptChange(change)).toBe(true);
      }
    }
    if (order === "text first") expect(reviewer.acceptChange(14)).toBe(true);
    if (order === "reject text") expect(reviewer.rejectChange(14)).toBe(true);
    reviewer.acceptAll();
    const saved = await reviewer.toBuffer();
    const copy = await FolioDocxReviewer.fromBuffer(saved);
    expect(copy.getChanges()).toEqual([]);
    const rows = copy.getContent();
    expect(rows.some((row) => row.text === "after")).toBe(true);
    const rejected = order === "reject text";
    expect(rows.some((row) => row.text === "X")).toBe(!rejected);
    expect(rows.find((row) => row.text === "A")?.table?.rowSpan).toBe(
      rejected ? 3 : 1,
    );
    expect(await marks(saved)).toEqual(
      rejected ? ["restart", "continue", "continue"] : [],
    );
  });
}

test("a populated final cell leaves the preceding pair merged", async () => {
  const reviewer = await open(await sample(insertion, 2));
  reviewer.acceptAll();
  const saved = await reviewer.toBuffer();
  const rows = (await FolioDocxReviewer.fromBuffer(saved)).getContent();
  expect(rows.find((row) => row.text === "A")?.table?.rowSpan).toBe(2);
  expect(rows.find((row) => row.text === "X")?.table?.rowSpan).toBe(1);
  expect(await marks(saved)).toEqual(["restart", "continue"]);
});

test("one undo returns the pending merge and its separate insertion", async () => {
  const bytes = await sample(insertion);
  const before = await open(bytes);
  const created = createCanonicalHarnessCase(
    await parseShapeDocument(bytes),
    "editing",
  );
  if (created.type !== "ready") throw new Error("Table could not open");
  const { driver } = created;
  try {
    const ids = before.getChanges().map((change) => change.id);
    expect(driver.history.resolveCanonicalRevisions(ids, "accept")).toBe(true);
    expect(
      await marks(
        (await saveCanonicalHarnessDocument(driver.snapshot())).bytes.slice()
          .buffer,
      ),
    ).toEqual([]);
    expect(driver.history.undo()).toBe(true);
    const saved = await saveCanonicalHarnessDocument(driver.snapshot());
    const restored = await open(saved.bytes);
    expect(restored.getChanges()).toEqual(before.getChanges());
    expect(restored.getContent().map((c) => c.text)).toEqual(
      before.getContent().map((c) => c.text),
    );
  } finally {
    driver.dispose();
  }
});

const stops =
  '<w:pPr><w:tabs><w:tab w:val="left" w:pos="127"/></w:tabs></w:pPr>';
test("paragraph tab stops leave the continuation empty", async () => {
  const reviewer = await open(await sample(stops));
  reviewer.acceptAll();
  expect(await marks(await reviewer.toBuffer())).toEqual([
    "restart",
    "continue",
    "continue",
  ]);
});

const firstColumn = async (bytes: ArrayBuffer) => {
  const xml = await readXml(bytes);
  return [...xml.matchAll(/<w:tr\b[^>]*>.*?<w:tc\b[^>]*>(.*?)<\/w:tc>/gsu)].map(
    ([, cell]) => cell ?? "",
  );
};
const visible = (r: FolioDocxReviewer) =>
  r
    .getContent()
    .flatMap(({ table }) =>
      table?.gridColumnIndex === 0 ? [[table.rowIndex, table.rowSpan]] : [],
    );

for (const length of [3, 4]) {
  for (let mask = 0; mask < 2 ** length; mask++) {
    const pattern = mask.toString(2).padStart(length, "0");
    test("vertical merge keeps occupied cells visible " + pattern, async () => {
      const cells = Array.from(pattern, (bit, i) =>
        bit === "1" ? text("content" + String(i)) : "",
      );
      const reviewer = await open(await packageWithRows(pending(cells)));
      reviewer.acceptAll();
      const saved = await reviewer.toBuffer();
      const column = await firstColumn(saved);
      const firstOccupied = pattern.indexOf("1", 1);
      const span = firstOccupied < 0 ? length : firstOccupied;
      const expected: number[][] = [[0, span]];
      for (let i = span; i < length; i++) expected.push([i, 1]);
      expect(visible(reviewer)).toEqual(expected);
      expect(visible(await FolioDocxReviewer.fromBuffer(saved))).toEqual(
        expected,
      );
      expect(column).toHaveLength(length);
      for (const [i, cell] of column.entries()) {
        if (pattern[i] === "1") expect(cell).toContain("content" + String(i));
        if (i >= span || span === 1) expect(cell).not.toContain("<w:vMerge");
        else if (i === 0) expect(cell).toContain('<w:vMerge w:val="restart"');
        else expect(cell).toMatch(/<w:vMerge(?: w:val="continue")?\s*\/>/u);
      }
    });
  }
}

test("a single merge decision leaves an occupied continuation visible", async () => {
  const rows =
    cellRow('<w:vMerge w:val="restart"/>', text("owner")) +
    cellRow("<w:vMerge/>", "") +
    cellRow('<w:cellMerge w:id="10" ' + by + ' w:vMerge="cont"/>', text("X"));
  const reviewer = await open(await packageWithRows(rows));
  expect(reviewer.acceptChange(10)).toBe(true);
  const saved = await reviewer.toBuffer();
  expect((await firstColumn(saved))[2]).toContain("X");
  expect(await marks(saved)).toEqual(["restart", "continue"]);
  expect(visible(await FolioDocxReviewer.fromBuffer(saved))).toEqual([
    [0, 2],
    [2, 1],
  ]);
});

test("authored merges in the same column keep their original marks", async () => {
  const original =
    cellRow('<w:vMerge w:val="restart"/>', text("owner")) +
    cellRow("<w:vMerge/>", text("original"));
  const reviewer = await open(
    await packageWithRows(
      original + pending([text("A"), text("B"), ""]) + original,
    ),
  );
  reviewer.acceptAll();
  const xml = await readXml(await reviewer.toBuffer());
  expect(xml.match(/<w:vMerge\b[^>]*>/gu)).toEqual([
    '<w:vMerge w:val="restart"/>',
    "<w:vMerge/>",
    '<w:vMerge w:val="restart"/>',
    "<w:vMerge/>",
  ]);
  expect(xml.match(/>original</gu)).toHaveLength(2);
});

test("the visibility rule includes non-text records and pending deletions", () => {
  const content: ParagraphContent[] = [
    {
      type: "run",
      content: [
        {
          type: "drawing",
          image: {
            type: "image",
            size: { width: 1, height: 1 },
            wrap: { type: "inline" },
          },
        },
      ],
    },
    {
      type: "simpleField",
      instruction: " PAGE ",
      fieldType: "PAGE",
      content: [],
    },
    { type: "commentRangeStart", id: 2 },
    { type: "run", content: [{ type: "footnoteRef", id: 1 }] },
    {
      type: "deletion",
      info: { id: 5, author: "B" },
      content: [{ type: "run", content: [{ type: "text", text: "X" }] }],
    },
  ];
  for (const item of content)
    expect(
      tableCellHasMeaningfulContent({
        type: "tableCell",
        content: [{ type: "paragraph", content: [item] }],
      }),
    ).toBe(true);
});

// A tracked merge may state its revised geometry alongside the pending record.
const stated = (index: number, original = false) => {
  const mark = index === 0 ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>";
  const prior = original
    ? ` w:vMergeOrig="${index === 0 ? "rest" : "cont"}"`
    : "";
  return mark + record(index, prior);
};
const foreign =
  '<w:ins w:id="25" w:author="Other">' + text("Later") + "</w:ins>";

test("extending an existing merge keeps the original pair and leaves new words visible", async () => {
  const rows =
    cellRow(stated(0, true), text("A")) +
    cellRow(stated(1, true), "") +
    cellRow(stated(2), foreign) +
    cellRow(stated(3), "");
  const reviewer = await open(await packageWithRows(rows));
  reviewer.acceptAll();
  const saved = await reviewer.toBuffer();
  expect((await readXml(saved)).match(/<w:vMerge\b[^>]*>/gu)).toEqual([
    '<w:vMerge w:val="restart"/>',
    "<w:vMerge/>",
  ]);
  expect(visible(await FolioDocxReviewer.fromBuffer(saved))).toEqual([
    [0, 2],
    [2, 1],
    [3, 1],
  ]);
});

for (const reopen of [false, true]) {
  test(
    "an accepted merge keeps a second author's pending words visible, reopen " +
      String(reopen),
    async () => {
      const bytes = await packageWithRows(
        cellRow(stated(0), text("A")) +
          cellRow(stated(1), foreign) +
          cellRow(stated(2), ""),
      );
      const first = await open(bytes);
      const reviewer = reopen
        ? await FolioDocxReviewer.fromBuffer(await first.toBuffer())
        : first;
      const changes = reviewer
        .getChanges()
        .filter((c) => c.type === "cellMerged");
      expect(changes.length).toBeGreaterThan(0);
      for (const merge of changes) {
        if (reviewer.getChanges().some((c) => c.id === merge.id))
          expect(reviewer.acceptChange(merge)).toBe(true);
      }
      const saved = await reviewer.toBuffer();
      expect(await marks(saved)).toEqual([]);
      const copy = await FolioDocxReviewer.fromBuffer(saved);
      expect(copy.getChanges().find((c) => c.id === 25)?.author).toBe("Other");
      expect(copy.getContent().some((c) => c.text === "Later")).toBe(true);
      expect(copy.rejectChange(25)).toBe(true);
      const rejected = await copy.toBuffer();
      expect(await marks(rejected)).toEqual([]);
      expect(visible(await FolioDocxReviewer.fromBuffer(rejected))).toEqual([
        [0, 1],
        [1, 1],
        [2, 1],
      ]);
      expect(await readXml(rejected)).not.toContain("Later");
    },
  );
}

const pendingColumn = (count: number) =>
  packageWithRows(
    Array.from({ length: count }, (_, index) =>
      cellRow(stated(index), [text("A"), foreign][index] ?? ""),
    ).join(""),
  );

test("undoing one merge decision restores the pending records and their displayed grid", async () => {
  const bytes = await pendingColumn(3);
  const before = await open(bytes);
  const created = createCanonicalHarnessCase(
    await parseShapeDocument(bytes),
    "editing",
  );
  if (created.type !== "ready") throw new Error("Table could not open");
  const { driver } = created;
  try {
    expect(driver.history.resolveCanonicalRevisions([11], "accept")).toBe(true);
    expect(
      await marks(
        (await saveCanonicalHarnessDocument(driver.snapshot())).bytes.slice()
          .buffer,
      ),
    ).toEqual([]);
    expect(driver.history.undo()).toBe(true);
    const saved = await saveCanonicalHarnessDocument(driver.snapshot());
    expect(await marks(saved.bytes.slice().buffer)).toEqual([
      "restart",
      "continue",
      "continue",
    ]);
    expect((await open(saved.bytes)).getChanges()).toEqual(before.getChanges());
  } finally {
    driver.dispose();
  }
});

for (const count of [3, 4]) {
  test(
    "each order of individual cell decisions keeps the words visible in " +
      String(count) +
      " rows",
    async () => {
      const bytes = await pendingColumn(count);
      const initial = await open(bytes);
      const changes = initial.getChanges();
      const cells = changes.filter((c) => c.type === "cellMerged");
      expect(cells).toHaveLength(count);
      const visit = async (source: Uint8Array, remaining: typeof cells) => {
        for (const change of remaining)
          for (const decision of ["accept", "reject"]) {
            const reader = await open(source);
            expect(
              decision === "accept"
                ? reader.acceptChange(change)
                : reader.rejectChange(change),
            ).toBe(true);
            const saved = await reader.toBuffer();
            const next = remaining.filter((c) => c.id !== change.id);
            expect(await marks(saved)).toEqual([]);
            const reopened = await FolioDocxReviewer.fromBuffer(saved);
            expect(reopened.getChanges()).toEqual(
              changes.filter(
                (c) =>
                  c.type !== "cellMerged" || next.some((n) => n.id === c.id),
              ),
            );
            expect(reopened.getContent().some((c) => c.text === "Later")).toBe(
              true,
            );
            await visit(new Uint8Array(saved), next);
          }
      };
      await visit(bytes, cells);
    },
    60000,
  );
}

test("an empty nested table counts as cell content and stays visible after acceptance", async () => {
  const nested =
    '</w:p><w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>' +
    '<w:tr><w:tc><w:tcPr><w:shd w:val="clear" w:fill="FF0000"/></w:tcPr><w:p/></w:tc></w:tr>' +
    "</w:tbl><w:p>";
  const bytes = await packageWithRows(pending([text("A"), nested]));
  const reviewer = await open(bytes);
  reviewer.acceptAll();
  const saved = await reviewer.toBuffer();
  expect(await marks(saved)).toEqual([]);
  expect(await readXml(saved)).toContain("FF0000");
  const reopened = await FolioDocxReviewer.fromBuffer(saved);
  expect(reopened.getChanges()).toEqual([]);
  expect(
    reopened.getContent().find((row) => row.text === "A")?.table?.rowSpan,
  ).toBe(1);
  expect(
    reopened.getContent().some((row) => (row.table?.tableIndex ?? 0) > 0),
  ).toBe(true);
});

test("deciding single merge records one by one stands alone without merging the empty prefix", async () => {
  const bytes = await packageWithRows(pending([text("A"), "", text("X")]));
  let current = bytes;
  for (const id of [10, 11, 12]) {
    const reader = await open(current);
    expect(reader.acceptChange(id)).toBe(true);
    current = new Uint8Array(await reader.toBuffer());
  }
  expect(await marks(current.slice().buffer)).toEqual([]);
  const reopened = await open(current);
  expect(
    reopened.getChanges().filter((change) => change.type === "cellMerged"),
  ).toEqual([]);
  expect(visible(reopened)).toEqual([
    [0, 1],
    [1, 1],
    [2, 1],
  ]);
});
