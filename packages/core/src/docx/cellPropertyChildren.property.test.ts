/**
 * A cell's property set is written with each child element at most once.
 *
 * `CT_TcPr` declares every child at most once, so a save that writes one
 * twice violates the schema. The property reads a cell whose `w:tcPr`
 * holds any subset of its declared children, in schema order and with values
 * the reader models or captures, and perhaps a foreign element sharing a
 * declared child's local name. It saves the document unedited and after
 * setting one of the cell's properties, and expects each declared child
 * written at most once and the foreign element kept.
 */
import { Result } from "better-result";
import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { Document } from "../types/document";
import {
  CONTAINER_CHILDREN,
  type DeclaredChild,
} from "./containerChildren.gen";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import { serializeTable } from "./serializer/tableSerializer";
import { parseTable } from "./tableParser";
import {
  findChild,
  getLocalName,
  getNamespaceUri,
  parseXmlDocument,
} from "./xmlParser";

setDefaultTimeout(propertyTestTimeout(120_000));

const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const CELL_BLOCK_ID = "20000001";
const GRID_COLUMNS = 3;
const GRID_COLUMN_WIDTH = 100;

/**
 * Forms a source may state for each declared `w:tcPr` child: some the reader
 * models, some it captures. Total over the declared children, so a schema
 * change that adds one fails to compile until it has forms here.
 */
const CELL_PROPERTY_FORMS = {
  cnfStyle: ['<w:cnfStyle w:val="100000000000"/>'],
  tcW: [
    `<w:tcW w:w="${GRID_COLUMNS * GRID_COLUMN_WIDTH}" w:type="dxa"/>`,
    `<w:tcW w:w="${GRID_COLUMN_WIDTH}" w:type="dxa"/>`,
    '<w:tcW w:w="0" w:type="auto"/>',
    "<w:tcW/>",
  ],
  gridSpan: [
    '<w:gridSpan w:val="0"/>',
    '<w:gridSpan w:val="1"/>',
    '<w:gridSpan w:val="2"/>',
    `<w:gridSpan w:val="${GRID_COLUMNS}"/>`,
  ],
  hMerge: ['<w:hMerge w:val="restart"/>', "<w:hMerge/>"],
  vMerge: ['<w:vMerge w:val="restart"/>', "<w:vMerge/>"],
  tcBorders: [
    '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>',
  ],
  shd: ['<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>', "<w:shd/>"],
  noWrap: ["<w:noWrap/>", '<w:noWrap w:val="0"/>'],
  tcMar: ['<w:tcMar><w:left w:w="100" w:type="dxa"/></w:tcMar>'],
  textDirection: [
    '<w:textDirection w:val="btLr"/>',
    '<w:textDirection w:val="lrTbV"/>',
    '<w:textDirection w:val="wobble"/>',
  ],
  tcFitText: ["<w:tcFitText/>"],
  vAlign: ['<w:vAlign w:val="center"/>', '<w:vAlign w:val="both"/>'],
  hideMark: ["<w:hideMark/>"],
  headers: ['<w:headers><w:header w:val="h1"/></w:headers>'],
  cellIns: ['<w:cellIns w:id="5" w:author="A" w:date="2026-01-01T00:00:00Z"/>'],
  cellDel: ['<w:cellDel w:id="6" w:author="A"/>'],
  cellMerge: ['<w:cellMerge w:id="7" w:author="A" w:vMerge="rest"/>'],
  tcPrChange: [
    '<w:tcPrChange w:id="8" w:author="A"><w:tcPr><w:vAlign w:val="top"/></w:tcPr></w:tcPrChange>',
    '<w:tcPrChange w:id="8" w:author="A"><w:tcPr><w:gridSpan w:val="1"/></w:tcPr></w:tcPrChange>',
  ],
} as const satisfies Record<
  DeclaredChild<"cell-properties">,
  readonly string[]
>;

const CELL_PROPERTY_PATCHES = [
  { verticalAlign: "bottom" },
  { textDirection: "tbRl" },
  { noWrap: true },
  { fitText: true },
  { hideMark: true },
  { width: { value: 200, type: "dxa" } },
  { shading: { pattern: "clear", fill: { rgb: "00FF00" } } },
] as const;

const VENDOR_NAMESPACE = "urn:example:vendor";
const W14_NAMESPACE = "http://schemas.microsoft.com/office/word/2010/wordml";
const FOREIGN_NAMESPACES: ReadonlySet<string | undefined> = new Set([
  VENDOR_NAMESPACE,
  W14_NAMESPACE,
]);
// The `w14` ones bind their prefix only on the document root, as a package's
// canonical prefixes usually are.
const FOREIGN_CHILDREN = [
  `<x:vAlign xmlns:x="${VENDOR_NAMESPACE}"/>`,
  `<x:gridSpan xmlns:x="${VENDOR_NAMESPACE}" x:val="9"/>`,
  `<x:shd xmlns:x="${VENDOR_NAMESPACE}"/>`,
  `<x:textDirection xmlns:x="${VENDOR_NAMESPACE}"/>`,
  `<w14:vAlign/>`,
  `<w14:gridSpan w14:val="9"/>`,
] as const;

const ROW_LAYOUTS = ["alone", "first of three"] as const;

const plainCell = (id: number) =>
  `<w:tc><w:p w14:paraId="${String(20000100 + id)}"/></w:tc>`;

const readCell = async ({
  tcPr,
  layout,
}: {
  tcPr: string;
  layout: (typeof ROW_LAYOUTS)[number];
}): Promise<Document> => {
  const grid = `<w:gridCol w:w="${GRID_COLUMN_WIDTH}"/>`.repeat(GRID_COLUMNS);
  const cell = `<w:tc><w:tcPr>${tcPr}</w:tcPr><w:p w14:paraId="${CELL_BLOCK_ID}"><w:r><w:t>cell</w:t></w:r></w:p></w:tc>`;
  const firstRow =
    layout === "alone" ? cell : cell + plainCell(1) + plainCell(2);
  const body = `<w:tbl><w:tblPr/><w:tblGrid>${grid}</w:tblGrid><w:tr>${firstRow}</w:tr><w:tr>${plainCell(3)}${plainCell(4)}${plainCell(5)}</w:tr></w:tbl><w:p w14:paraId="10000001"/>`;
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

/**
 * The saved document's first `w:tcPr`: each declared child that appears more
 * than once, and how many foreign children it kept.
 */
const savedCellProperties = async (document: Document) => {
  const saved = await repackDocx(document, { updateModifiedDate: false });
  const xml =
    (await (await ZipArchive.read(saved)).entry("word/document.xml")?.text()) ??
    "";
  const cell = findChild(
    findChild(
      findChild(findChild(parseXmlDocument(xml), "w", "body"), "w", "tbl"),
      "w",
      "tr",
    ),
    "w",
    "tc",
  );
  const children = (findChild(cell, "w", "tcPr")?.elements ?? []).filter(
    (child) => child.type === "element",
  );
  const names = children.flatMap((child) =>
    FOREIGN_NAMESPACES.has(getNamespaceUri(child))
      ? []
      : [getLocalName(child.name)],
  );
  return {
    repeated: [
      ...new Set(names.filter((name, index) => names.indexOf(name) !== index)),
    ],
    foreign: children.length - names.length,
  };
};

test("a cell's property set is written with each child at most once", async () => {
  await assertProperty(
    fc.property(
      fc.tuple(
        ...CONTAINER_CHILDREN["cell-properties"].map((name) =>
          fc.option(fc.constantFrom(...CELL_PROPERTY_FORMS[name]), {
            nil: undefined,
          }),
        ),
      ),
      fc.constantFrom(...ROW_LAYOUTS),
      fc.constantFrom(...CELL_PROPERTY_PATCHES),
      fc.option(fc.constantFrom(...FOREIGN_CHILDREN), { nil: undefined }),
      async (children, layout, patch, foreign) => {
        const read = await readCell({
          tcPr: [...children, foreign]
            .filter((child) => child !== undefined)
            .join(""),
          layout,
        });
        const expected = {
          repeated: [],
          foreign: foreign === undefined ? 0 : 1,
        };
        expect(await savedCellProperties(read)).toEqual(expected);

        const edited = applyDocumentOps(read, [
          {
            type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
            story: OP_STORIES.MAIN,
            cells: [{ blockId: CELL_BLOCK_ID, patch }],
          },
        ]);
        expect(edited.isOk()).toBe(true);
        if (edited.isErr()) return;
        expect(await savedCellProperties(edited.value.document)).toEqual(
          expected,
        );
      },
    ),
    {
      id: "a cell's property set is written with each child at most once",
      numRuns: 300,
    },
  );
});

test("editing a cell keeps property snapshots under a different prefix", () => {
  const namespace =
    'xmlns:alt="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  type RevisionOptions = { name: string; child: string; id: number };
  const revision = ({ name, child, id }: RevisionOptions) =>
    `<w:${name}><w:${name}Change w:id="${id}" w:author="A"><alt:${name} ${namespace}>${child}</alt:${name}></w:${name}Change></w:${name}>`;
  const source = `<w:tbl ${NAMESPACES}>
    ${revision({ name: "tblPr", child: '<alt:jc alt:val="center"/>', id: 1 })}
    <w:tblGrid><w:gridCol/></w:tblGrid>
    <w:tr>
      ${revision({ name: "tblPrEx", child: '<alt:jc alt:val="right"/>', id: 2 })}
      ${revision({ name: "trPr", child: "<alt:cantSplit/>", id: 3 })}
      <w:tc>${revision({ name: "tcPr", child: '<alt:vAlign alt:val="top"/>', id: 4 })}<w:p/></w:tc>
    </w:tr></w:tbl>`;
  const root = parseXmlDocument(source);
  if (!root) return expect.unreachable("expected table XML");
  const table = parseTable(root, null, null, null, null, new Map());
  const cell = table?.rows.at(0)?.cells.at(0);
  if (!table || !cell) return expect.unreachable("expected a table cell");
  cell.formatting = { ...cell.formatting, verticalAlign: "bottom" };
  const saved = serializeTable(table, () => "<w:p/>");
  expect(saved).toContain('w:val="bottom"');
  expect(saved).toContain('<alt:jc alt:val="center"/>');
  expect(saved).toContain('<alt:jc alt:val="right"/>');
  expect(saved).toContain("<alt:cantSplit/>");
  expect(saved).toContain('<alt:vAlign alt:val="top"/>');
  for (const name of ["tblPr", "tblPrEx", "trPr", "tcPr"])
    expect(saved).toContain(`<alt:${name} `);
});

test.each(["trPr", "tcPr"])(
  "replays %s beyond the child rebuild budget unchanged",
  (name) => {
    const properties = `<w:${name}>${'<x:extra xmlns:x="urn:example:extra"/>'.repeat(4097)}</w:${name}>`;
    const source = `<w:tbl ${NAMESPACES}><w:tblGrid><w:gridCol/></w:tblGrid><w:tr>${
      name === "trPr" ? properties : ""
    }<w:tc>${name === "tcPr" ? properties : ""}<w:p/></w:tc></w:tr></w:tbl>`;
    const root = parseXmlDocument(source);
    if (!root) return expect.unreachable("expected table XML");
    const table = parseTable(root, null, null, null, null, new Map());
    if (!table) return expect.unreachable("expected table");
    const save = () => serializeTable(table, () => "<w:p/>");
    expect(save()).toContain(properties);
    const row = table.rows.at(0);
    const cell = row?.cells.at(0);
    if (!row || !cell) return expect.unreachable("expected a table cell");
    if (name === "trPr")
      row.formatting = { ...row.formatting, cantSplit: true };
    else cell.formatting = { ...cell.formatting, verticalAlign: "bottom" };
    const rebuilt = Result.try({ try: save, catch: (cause) => cause });
    if (rebuilt.isOk()) return expect.unreachable("expected a rebuild refusal");
    expect(rebuilt.error).toMatchObject({
      _tag: "InvalidPreservedChildXmlError",
      index: -1,
      message:
        "Preserved container markup exceeds its aggregate resource budget",
    });
  },
);

test.each([0, 1])(
  "a single full-width cell keeps an explicit grid span of %i once",
  async (span) => {
    const doc = await readCell({
      layout: "alone",
      tcPr: `<w:tcW w:w="${GRID_COLUMNS * GRID_COLUMN_WIDTH}" w:type="dxa"/><w:gridSpan w:val="${span}"/>`,
    });
    const saved = await ZipArchive.read(
      await repackDocx(doc, { bodyAuthority: "model" }),
    );
    const xml = await saved.entry("word/document.xml")?.text();
    expect(xml?.match(/<w:gridSpan\b[^>]*\/>/g)).toEqual([
      `<w:gridSpan w:val="${span}"/>`,
    ]);
  },
);
