/**
 * Table, row and cell properties that cross the wire can be saved.
 *
 * The wire validator is the boundary a peer's table properties meet, in a
 * property patch or in a whole table: whatever it accepts is applied and
 * later written. The property replaces or removes one value at any depth of
 * a fully stated property set, so every nested record is reached, and holds
 * the validator to two things: a value of another JSON kind than the model
 * states is refused, and what it lets through applies and saves.
 */
import { panic } from "better-result";
import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  type DocumentOp,
  OP_STORIES,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { itemAt } from "../../../../test/itemAt";
import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { FIXED_KEYS } from "../ai-edits/table-geometry";
import type {
  BorderSpec,
  CellMargins,
  Document,
  PreservedMarkup,
  ShadingProperties,
  TableCellFormatting,
  TableFormatting,
  TablePropertyExceptionFormatting,
  TableRowFormatting,
} from "../types/document";
import {
  LEADING_CHILD,
  malformed,
  pathsIn,
  peerBatch,
  REPLACEMENTS,
  WIRE_ID_BOUNDARIES,
} from "./__tests__/wireMutations";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";

setDefaultTimeout(propertyTestTimeout(60_000));

const CELL_BLOCK_ID = "20000001";
const BODY_BLOCK_ID = "10000001";
const NAMESPACES = [
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
  'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"',
].join(" ");
const BODY_PARAGRAPH = `<w:p w14:paraId="${BODY_BLOCK_ID}"><w:r><w:t>a</w:t></w:r></w:p>`;
const TABLE = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="${CELL_BLOCK_ID}"><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

/** Every captured property element, one carrying a prefix bound on the root. */
const CAPTURED_TABLE = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblLook w:val="04A0" w14:unknown="1"/></w:tblPr><w:tblGrid w14:kept="1"><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tblPrEx><w:tblW w:w="4000" w:type="dxa"/></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p w14:paraId="30000001"><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

const documentOf = async (body: string): Promise<Document> => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NAMESPACES}><w:body>${body}<w:sectPr/></w:body></w:document>`,
  );
  return parseDocx((await zip.generate()).buffer, { preloadFonts: false });
};

const BORDER = {
  style: "single",
  color: { rgb: "FF0000" },
  size: 4,
  space: 0,
  shadow: false,
  frame: false,
} satisfies BorderSpec;
const SHADING = {
  fill: { rgb: "CCCCCC" },
  pattern: "clear",
} satisfies ShadingProperties;
const MARGINS = {
  top: { value: 0, type: "dxa" },
  bottom: { value: 0, type: "dxa" },
  left: { value: 108, type: "dxa" },
  right: { value: 108, type: "dxa" },
} satisfies CellMargins;
const CONDITIONAL = {
  firstRow: true,
  lastRow: false,
  firstColumn: true,
  lastColumn: false,
  oddHBand: true,
  evenHBand: false,
  oddVBand: true,
  evenVBand: false,
  nwCell: false,
  neCell: false,
  swCell: false,
  seCell: false,
};
const PRESERVED = {
  children: [
    {
      index: 0,
      xml: '<w:tblHeader xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    },
    LEADING_CHILD,
  ],
} satisfies PreservedMarkup;

/** Every nested record the model states for table properties, each with a value. */
const TABLE_STATED_IN_FULL = {
  width: { value: 5000, type: "pct" },
  justification: "center",
  cellSpacing: { value: 20, type: "dxa" },
  indent: { value: 100, type: "dxa" },
  borders: {
    top: BORDER,
    bottom: BORDER,
    left: BORDER,
    right: BORDER,
    insideH: BORDER,
    insideV: BORDER,
  },
  cellMargins: MARGINS,
  layout: "fixed",
  styleId: "TableGrid",
  look: {
    val: "04A0",
    firstColumn: true,
    firstRow: true,
    lastColumn: false,
    lastRow: false,
    noHBand: false,
    noVBand: true,
  },
  shading: SHADING,
  overlap: "never",
  floating: {
    horzAnchor: "page",
    vertAnchor: "text",
    tblpX: 720,
    tblpXSpec: "left",
    tblpY: 360,
    tblpYSpec: "top",
    topFromText: 0,
    bottomFromText: 0,
    leftFromText: 180,
    rightFromText: 180,
  },
  bidi: false,
  caption: "Caption",
  description: "Description",
  rowBandSize: 1,
  columnBandSize: 1,
  preserved: PRESERVED,
  gridChange: {
    id: 7,
    columns: [{ kind: "stated", width: 1200 }, { kind: "unstated" }],
    geometryChange: { type: "deleteColumn", revisionIds: [7] },
  },
} satisfies TableFormatting;

const EXTRA_ATTRIBUTE = {
  namespace: "urn:extra",
  name: "extra",
  value: "kept",
  foreignNamespace: {
    preferredPrefix: "x",
    compatibility: "required" as const,
  },
};

const ROW_STATED_IN_FULL = {
  gridBefore: 1,
  widthBefore: { value: 300, type: "dxa" },
  gridAfter: 1,
  widthAfter: { value: 300, type: "dxa" },
  height: { value: 400, type: "dxa" },
  heightRule: "atLeast",
  header: true,
  cantSplit: false,
  justification: "left",
  hidden: false,
  conditionalFormat: CONDITIONAL,
  preserved: PRESERVED,
  preservedAttributes: [EXTRA_ATTRIBUTE],
} satisfies TableRowFormatting;

const CELL_STATED_IN_FULL = {
  width: { value: 2000, type: "dxa" },
  borders: {
    top: BORDER,
    bottom: BORDER,
    left: BORDER,
    right: BORDER,
    insideH: BORDER,
    insideV: BORDER,
    topLeftToBottomRight: BORDER,
    topRightToBottomLeft: BORDER,
  },
  margins: MARGINS,
  shading: SHADING,
  verticalAlign: "center",
  textDirection: "btLr",
  gridSpan: 1,
  vMerge: "restart",
  fitText: false,
  noWrap: true,
  hideMark: false,
  conditionalFormat: CONDITIONAL,
  preserved: PRESERVED,
  preservedAttributes: [EXTRA_ATTRIBUTE],
} satisfies TableCellFormatting;

const EXCEPTIONS_STATED_IN_FULL = {
  width: { value: 4000, type: "dxa" },
  justification: "right",
  cellSpacing: { value: 10, type: "dxa" },
  indent: { value: 50, type: "dxa" },
  borders: { top: BORDER, insideV: BORDER },
  shading: SHADING,
  layout: "autofit",
  cellMargins: MARGINS,
  look: { firstRow: true, noVBand: false },
  preserved: PRESERVED,
} satisfies TablePropertyExceptionFormatting;

test("geometry excludes exactly the fields refused by property edits", async () => {
  const doc = await documentOf(TABLE + BODY_PARAGRAPH);
  for (const [type, fixed, fields] of [
    [
      DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
      FIXED_KEYS.tablePropertyChange,
      {
        ...TABLE_STATED_IN_FULL,
        sourceXml: "",
        gridSourceXml: "",
      } satisfies Record<Extract<keyof TableFormatting, string>, unknown>,
    ],
    [
      DOCUMENT_OP_TYPES.SET_ROW_PROPS,
      FIXED_KEYS.tableRowPropertyChange,
      { ...ROW_STATED_IN_FULL, sourceXml: "" } satisfies Record<
        Extract<keyof TableRowFormatting, string>,
        unknown
      >,
    ],
    [
      DOCUMENT_OP_TYPES.SET_CELL_PROPS,
      FIXED_KEYS.tableCellPropertyChange,
      { ...CELL_STATED_IN_FULL, sourceXml: "" } satisfies Record<
        Extract<keyof TableCellFormatting, string>,
        unknown
      >,
    ],
  ] as const) {
    const refused = Object.keys(fields).filter((key) =>
      applyDocumentOps(doc, [
        {
          story: OP_STORIES.MAIN,
          ...(type === DOCUMENT_OP_TYPES.SET_CELL_PROPS
            ? {
                type,
                cells: [{ blockId: CELL_BLOCK_ID, patch: { [key]: null } }],
              }
            : { type, blockId: CELL_BLOCK_ID, patch: { [key]: null } }),
        },
      ]).isErr(),
    );
    expect(refused.sort()).toEqual([...fixed].sort());
  }
});

// A property edit sets these; grid slots, spans, merges, the grid change and
// captured markup belong to the structural operations, so a patch naming one
// is refused on the wire as apply refuses it.
const {
  preserved: _tablePreserved,
  gridChange: _gridChange,
  ...TABLE_PATCH
} = TABLE_STATED_IN_FULL;
const {
  gridBefore: _gridBefore,
  gridAfter: _gridAfter,
  preserved: _rowPreserved,
  preservedAttributes: _rowAttributes,
  ...ROW_PATCH
} = ROW_STATED_IN_FULL;
const {
  gridSpan: _gridSpan,
  vMerge: _vMerge,
  preserved: _cellPreserved,
  preservedAttributes: _cellAttributes,
  ...CELL_PATCH
} = CELL_STATED_IN_FULL;
const STRUCTURAL_IN_A_PATCH = [
  [
    DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
    { gridChange: TABLE_STATED_IN_FULL.gridChange },
  ],
  [DOCUMENT_OP_TYPES.SET_TABLE_PROPS, { preserved: PRESERVED }],
  [DOCUMENT_OP_TYPES.SET_ROW_PROPS, { gridBefore: 1 }],
  [DOCUMENT_OP_TYPES.SET_ROW_PROPS, { preservedAttributes: [EXTRA_ATTRIBUTE] }],
  [
    DOCUMENT_OP_TYPES.SET_CELL_PROPS,
    { preservedAttributes: [EXTRA_ATTRIBUTE] },
  ],
  [DOCUMENT_OP_TYPES.SET_CELL_PROPS, { gridSpan: 2 }],
  [DOCUMENT_OP_TYPES.SET_CELL_PROPS, { vMerge: "restart" }],
] as const;

type Path = readonly (string | number)[];
type Case = {
  name: string;
  /** The JSON a peer sends, before any value in it is replaced. */
  stated: unknown;
  /** The paths the property replaces or removes. */
  paths: readonly Path[];
  /** Whether a null at `path` removes the key, as a patch's top level does. */
  nullStates: (path: Path) => boolean;
  op: (json: unknown) => unknown;
  target: () => Promise<Document>;
};

const patchCase = (
  type:
    | typeof DOCUMENT_OP_TYPES.SET_TABLE_PROPS
    | typeof DOCUMENT_OP_TYPES.SET_ROW_PROPS
    | typeof DOCUMENT_OP_TYPES.SET_CELL_PROPS,
  stated: object,
): Case => ({
  name: type,
  stated,
  paths: pathsIn(stated),
  nullStates: (path) => path.length === 1,
  op: (patch) => ({
    story: OP_STORIES.MAIN,
    ...(type === DOCUMENT_OP_TYPES.SET_CELL_PROPS
      ? { type, cells: [{ blockId: CELL_BLOCK_ID, patch }] }
      : { type, blockId: CELL_BLOCK_ID, patch }),
  }),
  target: () => documentOf(TABLE + BODY_PARAGRAPH),
});

/** A whole table carrying every stated property set, inserted by a peer. */
const tableCase = async (): Promise<Case> => {
  const source = await documentOf(TABLE + BODY_PARAGRAPH);
  const table = source.package.document.content.at(0);
  const row = table?.type === "table" ? table.rows.at(0) : undefined;
  const cell = row?.cells.at(0);
  if (table?.type !== "table" || row === undefined || cell === undefined)
    throw new Error("The source has no table.");
  table.formatting = {
    ...TABLE_STATED_IN_FULL,
    sourceXml: "<w:tblPr/>",
    gridSourceXml: "<w:tblGrid/>",
  };
  row.formatting = { ...ROW_STATED_IN_FULL, sourceXml: "<w:trPr/>" };
  row.tablePropertyExceptions = {
    ...EXCEPTIONS_STATED_IN_FULL,
    sourceXml: "<w:tblPrEx/>",
  };
  cell.formatting = { ...CELL_STATED_IN_FULL, sourceXml: "<w:tcPr/>" };
  const under = (prefix: Path, value: unknown) =>
    pathsIn(value).map((path) => prefix.concat(path));
  return {
    name: DOCUMENT_OP_TYPES.INSERT_TABLE,
    stated: table,
    paths: [
      ...under(["formatting"], table.formatting),
      ...under(["rows", 0, "formatting"], row.formatting),
      ...under(
        ["rows", 0, "tablePropertyExceptions"],
        row.tablePropertyExceptions,
      ),
      ...under(["rows", 0, "cells", 0, "formatting"], cell.formatting),
    ],
    nullStates: () => false,
    op: (sent) => ({
      type: DOCUMENT_OP_TYPES.INSERT_TABLE,
      story: OP_STORIES.MAIN,
      at: { type: "before", blockId: BODY_BLOCK_ID },
      table: sent,
    }),
    target: () => documentOf(BODY_PARAGRAPH),
  };
};

const saves = async (target: Document, op: DocumentOp) => {
  const applied = applyDocumentOps(target, [op]);
  if (applied.isErr())
    throw new Error(`apply refused: ${applied.error.message}`);
  const saved = await repackDocx(applied.value.document, {
    updateModifiedDate: false,
  });
  await parseDocx(saved, { preloadFonts: false });
};

describe("table properties from the wire", () => {
  test("whatever the wire accepts applies and saves; a value of another kind is refused", async () => {
    const cases = [
      patchCase(DOCUMENT_OP_TYPES.SET_TABLE_PROPS, TABLE_PATCH),
      patchCase(DOCUMENT_OP_TYPES.SET_ROW_PROPS, ROW_PATCH),
      patchCase(DOCUMENT_OP_TYPES.SET_CELL_PROPS, CELL_PATCH),
      await tableCase(),
    ];
    const byName = new Map(cases.map((each) => [each.name, each]));
    const caseNamed = (name: string) =>
      byName.get(name) ?? panic(`No case is named ${name}.`);
    const targets = new Map<string, Document>();
    for (const each of cases) targets.set(each.name, await each.target());
    const targetOf = async (each: Case) =>
      targets.get(each.name) ?? each.target();

    for (const [type, patch] of STRUCTURAL_IN_A_PATCH)
      expect(
        peerBatch(type, {
          story: OP_STORIES.MAIN,
          ...(type === DOCUMENT_OP_TYPES.SET_CELL_PROPS
            ? { type, cells: [{ blockId: CELL_BLOCK_ID, patch }] }
            : { type, blockId: CELL_BLOCK_ID, patch }),
        }).isErr(),
      ).toBe(true);

    // A capture has the reader's form, one well-formed element: the writer
    // writes it as it stands, so any other form is refused, beside a full
    // property set or alone on an otherwise empty one.
    const table = itemAt(cases, cases.length - 1);
    for (const path of [
      ["formatting", "sourceXml"],
      ["formatting", "gridSourceXml"],
      ["rows", 0, "formatting", "sourceXml"],
      ["rows", 0, "tablePropertyExceptions", "sourceXml"],
      ["rows", 0, "cells", 0, "formatting", "sourceXml"],
    ])
      for (const capture of [
        "<w:tcPr>",
        "x",
        "a & b",
        "<w:tcPr/><w:p/>",
        "<w:tcPr/>x",
        '<?xml version="1.0"?><w:tcPr/>',
        "\uFEFF<w:tcPr/>",
        "<!--x--><w:tcPr/>",
        "<w:tcPr/><?x?>",
        " <w:tcPr/>",
      ])
        for (const alone of [false, true]) {
          const sent: unknown = JSON.parse(JSON.stringify(table.stated));
          let owner: unknown = sent;
          for (const key of path.slice(0, -2))
            owner = Reflect.get(Object(owner), key);
          const field = itemAt(path, path.length - 1);
          const record = itemAt(path, path.length - 2);
          if (alone) Reflect.set(Object(owner), record, { [field]: capture });
          else Reflect.set(Reflect.get(Object(owner), record), field, capture);
          expect(peerBatch(table.name, table.op(sent)).isErr()).toBe(true);
        }

    // A table as the reader read it, captures and all, crosses.
    const read = await documentOf(CAPTURED_TABLE + BODY_PARAGRAPH);
    const readTable = itemAt(read.package.document.content, 0);
    if (readTable.type !== "table") throw new Error("The read has no table.");
    const readRow = itemAt(readTable.rows, 0);
    expect([
      readTable.formatting?.sourceXml,
      readTable.formatting?.gridSourceXml,
      readRow.formatting?.sourceXml,
      readRow.tablePropertyExceptions?.sourceXml,
      itemAt(readRow.cells, 0).formatting?.sourceXml,
    ]).not.toContain(undefined);
    const crossed = peerBatch(table.name, table.op(readTable));
    if (crossed.isErr())
      throw new Error(`The read table was refused: ${crossed.error.message}`);

    // Each fully stated property set itself crosses and saves.
    for (const each of cases) {
      const accepted = peerBatch(each.name, each.op(each.stated));
      if (accepted.isErr())
        throw new Error(`${each.name} refused: ${accepted.error.message}`);
      for (const op of accepted.value.ops)
        await saves(await targetOf(each), op);
    }

    await assertProperty(
      fc.asyncProperty(
        fc
          .constantFrom(...byName.keys())
          .chain((name) =>
            fc.tuple(
              fc.constant(name),
              fc.constantFrom(...caseNamed(name).paths),
              fc.constantFrom(...REPLACEMENTS),
            ),
          ),
        async ([name, path, replacement]) => {
          const each = caseNamed(name);
          const { json, ofAnotherKind } = malformed({
            value: each.stated,
            path,
            replacement,
            nullStates: each.nullStates(path),
          });
          const decoded = peerBatch(each.name, each.op(json));
          if (ofAnotherKind) expect(decoded.isErr()).toBe(true);
          if (decoded.isErr()) return;
          for (const op of decoded.value.ops)
            await saves(await targetOf(each), op);
        },
      ),
      {
        id: "table properties the wire accepts apply and save, and one of another kind is refused",
        numRuns: 400,
        examples: [
          [[DOCUMENT_OP_TYPES.SET_TABLE_PROPS, ["borders", "top", "style"], 1]],
          [[DOCUMENT_OP_TYPES.SET_ROW_PROPS, ["height", "type"], "x"]],
          [
            [
              DOCUMENT_OP_TYPES.SET_CELL_PROPS,
              ["conditionalFormat", "nwCell"],
              1,
            ],
          ],
          [
            [
              DOCUMENT_OP_TYPES.INSERT_TABLE,
              ["formatting", "gridChange", "columns", 1, "kind"],
              1,
            ],
          ],
          [
            [
              DOCUMENT_OP_TYPES.INSERT_TABLE,
              ["rows", 0, "tablePropertyExceptions", "look", "firstRow"],
              "x",
            ],
          ],
          [
            [
              DOCUMENT_OP_TYPES.INSERT_TABLE,
              ["rows", 0, "cells", 0, "formatting", "gridSpan"],
              "x",
            ],
          ],
        ],
      },
    );
  });
});

test("both table property exception snapshots use the row's exception fields", async () => {
  const each = await tableCase();
  const source = await documentOf(TABLE + BODY_PARAGRAPH);
  const table = itemAt(source.package.document.content, 0);
  if (table.type !== "table") throw new Error("The source has no table.");
  const row = itemAt(table.rows, 0);
  for (const field of ["previousFormatting", "currentFormatting"] as const) {
    const snapshot = (formatting: unknown) =>
      peerBatch(
        each.name,
        each.op({
          ...table,
          rows: [
            {
              ...row,
              tablePropertyExceptionChanges: [
                {
                  type: "tablePropertyExceptionChange",
                  info: { id: 1, author: "A" },
                  [field]: formatting,
                },
              ],
            },
          ],
        }),
      );
    expect(snapshot(EXCEPTIONS_STATED_IN_FULL).isOk()).toBe(true);
    expect(snapshot({ look: { firstRow: "x" } }).isErr()).toBe(true);
    expect(
      snapshot({ gridChange: TABLE_STATED_IN_FULL.gridChange }).isErr(),
    ).toBe(true);
  }
});

test("table revision ids fit the writer's nonnegative revision domain", async () => {
  const each = await tableCase();
  const source = await documentOf(TABLE + BODY_PARAGRAPH);
  const table = itemAt(source.package.document.content, 0);
  if (table.type !== "table") throw new Error("The source has no table.");
  const row = itemAt(table.rows, 0);
  const cell = itemAt(row.cells, 0);
  for (const [id, accepted] of [
    [0, true],
    [2147483647, true],
    [-1, false],
    [2147483648, false],
  ] as const) {
    const info = { id, author: "A" };

    const patch = {
      type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
      story: OP_STORIES.MAIN,
      blockId: CELL_BLOCK_ID,
      patch: TABLE_PATCH,
    };

    for (const extra of [
      { revision: { ...info, date: "2026-01-01T00:00:00Z" } },
      { newIds: { revision: [id] } },
    ])
      expect(peerBatch("table-id", { ...patch, ...extra }).isOk()).toBe(
        accepted,
      );
    for (const sent of [
      { ...table, propertyChanges: [{ type: "tablePropertyChange", info }] },
      {
        ...table,
        rows: [
          { ...row, structuralChange: { type: "tableRowInsertion", info } },
        ],
      },
      {
        ...table,
        rows: [
          {
            ...row,
            cells: [
              {
                ...cell,
                structuralChange: { type: "tableCellDeletion", info },
              },
            ],
          },
        ],
      },
      {
        ...table,
        formatting: { gridChange: { ...TABLE_STATED_IN_FULL.gridChange, id } },
      },
    ])
      expect(peerBatch(each.name, each.op(sent)).isOk()).toBe(accepted);
  }
});

test("property captures bind their root, attributes and numeric identities", async () => {
  const each = await tableCase();
  const source = await documentOf(TABLE + BODY_PARAGRAPH);
  const table = itemAt(source.package.document.content, 0);
  if (table.type !== "table") throw new Error("Missing table");
  const row = itemAt(table.rows, 0);
  const cell = itemAt(row.cells, 0);
  const owners = {
    tblPr: (sourceXml: string) => ({ ...table, formatting: { sourceXml } }),
    tblGrid: (gridSourceXml: string) => ({
      ...table,
      formatting: { gridSourceXml },
    }),
    trPr: (sourceXml: string) => ({
      ...table,
      rows: [{ ...row, formatting: { sourceXml } }],
    }),
    tblPrEx: (sourceXml: string) => ({
      ...table,
      rows: [{ ...row, tablePropertyExceptions: { sourceXml } }],
    }),
    tcPr: (sourceXml: string) => ({
      ...table,
      rows: [{ ...row, cells: [{ ...cell, formatting: { sourceXml } }] }],
    }),
  };
  for (const [name, owner] of Object.entries(owners)) {
    const accepts = (xml: string) =>
      peerBatch(each.name, each.op(owner(xml))).isOk();
    expect(accepts(`<w:${name}/>`)).toBe(true);
    expect(
      accepts(
        `<s:${name} xmlns:s="http://purl.oclc.org/ooxml/wordprocessingml/main"/>`,
      ),
    ).toBe(true);
    for (const xml of [
      "<w:p/>",
      `<w:${name} xmlns:w="urn:other"/>`,
      `<w:${name}><f:child/></w:${name}>`,
      `<w:${name} f:attr="1"/>`,
      `<w:${name} xmlns:a1="urn:a" xmlns:a2="urn:a" a1:x="1" a2:x="2"/>`,
      `<w:${name}><w:ins w:id="2147483648"/></w:${name}>`,
    ])
      expect(accepts(xml)).toBe(false);
  }
});

test("table and row containers check preserved records and positioned bookmarks", async () => {
  const each = await tableCase();
  const source = await documentOf(TABLE + BODY_PARAGRAPH);
  const table = itemAt(source.package.document.content, 0);
  if (table.type !== "table") throw new Error("Missing table");
  const row = itemAt(table.rows, 0);
  const accepts = (value: unknown) =>
    peerBatch(each.name, each.op(value)).isOk();
  for (const fields of [
    { preserved: { children: [LEADING_CHILD] } },
    { preserved: { children: [{ index: 0, xml: "x" }] } },
    { bookmarks: [{ index: 0, marker: { type: "bookmarkStart", id: 2 } }] },
  ]) {
    expect(accepts({ ...table, ...fields })).toBe(false);
    expect(accepts({ ...table, rows: [{ ...row, ...fields }] })).toBe(false);
  }
  expect(
    accepts({
      ...table,
      rows: [{ ...row, preservedAttributes: [{ name: "a b", value: "1" }] }],
    }),
  ).toBe(false);
});

test("wire targets allow signed control ids but allocations require nonnegative ids", async () => {
  const doc = await documentOf(
    `<w:sdt><w:sdtPr><w:id w:val="-42"/></w:sdtPr><w:sdtContent>${BODY_PARAGRAPH}</w:sdtContent></w:sdt>`,
  );
  const control = itemAt(doc.package.document.content, 0);
  if (control.type !== "blockSdt") throw new Error("Missing control");
  const { properties } = control;
  expect(properties.id).toBe(-42);
  for (const [id, accepted] of [
    [-42, true],
    [0, true],
    ...WIRE_ID_BOUNDARIES,
  ] as const) {
    expect(
      peerBatch("control-allocation", {
        type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
        story: OP_STORIES.MAIN,
        blockId: CELL_BLOCK_ID,
        patch: TABLE_PATCH,
        newIds: { control: [id] },
      }).isOk(),
    ).toBe(accepted && id >= 0);
    expect(
      peerBatch("control-target", {
        type: DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL,
        story: OP_STORIES.MAIN,
        controlId: id,
        blockIds: [BODY_BLOCK_ID],
        expected: { id },
        properties: { id },
      }).isOk(),
    ).toBe(accepted);
  }
  expect(
    peerBatch("control", {
      type: DOCUMENT_OP_TYPES.SET_CONTENT_CONTROL,
      story: OP_STORIES.MAIN,
      controlId: properties.id,
      blockIds: [BODY_BLOCK_ID],
      expected: properties,
      properties,
    }).isOk(),
  ).toBe(true);
});

test("a comment inverse restores a signed control id from the document", async () => {
  const doc = await documentOf(BODY_PARAGRAPH);
  const paragraph = itemAt(doc.package.document.content, 0);
  if (paragraph.type !== "paragraph") throw new Error("Missing paragraph");
  paragraph.content.push({
    type: "inlineSdt",
    properties: { id: -42, sdtType: "richText" },
    content: [{ type: "commentReference", id: 1 }],
  });
  doc.package.document.comments = [
    {
      id: 1,
      author: "A",
      content: [{ type: "paragraph", paraId: "20000001", content: [] }],
    },
  ];
  const deleted = applyDocumentOps(doc, [
    { type: DOCUMENT_OP_TYPES.DELETE_COMMENT, id: 1, scope: "thread" },
  ]).unwrap();
  const inverse = itemAt(deleted.inverse, 0);
  expect(inverse).toMatchObject({
    type: DOCUMENT_OP_TYPES.RESTORE_COMMENT_STATE,
    scaffoldIds: { control: [-42] },
  });
  const batch = peerBatch("restore-control", inverse).unwrap();
  const restored = applyDocumentOps(deleted.document, batch.ops).unwrap();
  expect(restored.document.package.document.content).toEqual(
    doc.package.document.content,
  );
});

test("generated reader tables cross with captured properties and positioned records", async () => {
  const each = await tableCase();
  await assertProperty(
    fc.asyncProperty(
      fc.array(fc.integer({ min: 1, max: 4 }), { minLength: 1, maxLength: 4 }),
      fc.constantFrom("w", "alt"),
      fc.boolean(),
      async (widths, prefix, strict) => {
        const uri = strict
          ? "http://purl.oclc.org/ooxml/wordprocessingml/main"
          : "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const grid = '<w:gridCol w:w="1200"/>'.repeat(Math.max(...widths));
        const rows = widths
          .map((width, i) => {
            const cell =
              '<w:tc><w:tcPr><w:vAlign w:val="top"/></w:tcPr><w:p/></w:tc>';
            return `<w:tr w:rsidR="00000001"><w:tblPrEx><w:tblW w:type="auto" w:w="0"/></w:tblPrEx><w:trPr><w:cantSplit/></w:trPr><w:bookmarkStart w:id="${i + 1}" w:name="r${i}"/>${cell.repeat(width)}<w:bookmarkEnd w:id="${i + 1}"/></w:tr>`;
          })
          .join("");
        const xml =
          `<w:tbl xmlns:${prefix}="${uri}"><w:tblPr><w:tblCaption w:val="C"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid><w:bookmarkStart w:id="0" w:name="t"/>${rows}<w:bookmarkEnd w:id="0"/></w:tbl>`.replaceAll(
            "w:",
            prefix + ":",
          );
        const doc = await documentOf(xml + BODY_PARAGRAPH);
        const table = itemAt(doc.package.document.content, 0);
        if (table.type !== "table") throw new Error("Missing generated table");
        expect(table.rows).toHaveLength(widths.length);
        expect(table.bookmarks).toHaveLength(2);
        expect(itemAt(table.rows, 0).bookmarks).toHaveLength(2);
        expect(peerBatch(each.name, each.op(table)).isOk()).toBe(true);
      },
    ),
    {
      id: "generated tables retain captured and positioned records across the wire",
      numRuns: 100,
    },
  );
});

test("property edits keep attributes on row and cell properties", async () => {
  await assertProperty(
    fc.asyncProperty(fc.nat(), async (id) => {
      const uri = `urn:extension:${id}`;
      const source = TABLE.replace(
        "<w:tr>",
        `<w:tr xmlns:x="${uri}"><w:trPr x:r${id}="row"/>`,
      ).replace("<w:tc>", `<w:tc><w:tcPr x:c${id}="cell"/>`);
      const doc = await documentOf(source + BODY_PARAGRAPH);
      const applied = applyDocumentOps(doc, [
        {
          type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
          story: OP_STORIES.MAIN,
          blockId: CELL_BLOCK_ID,
          patch: { cantSplit: true },
        },
        {
          type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
          story: OP_STORIES.MAIN,
          cells: [{ blockId: CELL_BLOCK_ID, patch: { noWrap: true } }],
        },
      ]);
      if (applied.isErr()) return panic(applied.error.message);
      const restored = applyDocumentOps(
        applied.value.document,
        applied.value.inverse,
      ).unwrap();
      expect(restored.document.package.document).toStrictEqual(
        doc.package.document,
      );
      const saved = await repackDocx(applied.value.document, {
        updateModifiedDate: false,
      });
      const xml = await (
        await ZipArchive.read(saved)
      )
        .entry("word/document.xml")
        ?.text();
      expect(xml).toContain(`x:r${id}="row"`);
      expect(xml).toContain(`x:c${id}="cell"`);
      expect(xml).toContain(`xmlns:x="${uri}"`);
    }),
    {
      id: "row and cell property attributes survive formatting edits",
      numRuns: 20,
    },
  );
});
