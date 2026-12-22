import { panic } from "better-result";
import { expect, test } from "bun:test";
import { Fragment, Slice } from "prosemirror-model";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  applyDocumentOps,
  DOCUMENT_OP_TYPES,
  OP_STORIES,
  REVISION_DECISIONS,
} from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import { tableCellShapeFrom } from "../ai-edits/table-template";
import { fromProseDoc } from "../prosemirror/conversion/fromProseDoc";
import { toProseDoc } from "../prosemirror/conversion/toProseDoc";
import { singletonManager } from "../prosemirror/schema";
import {
  pastedCells,
  pastedSliceWithNewTableCells,
} from "../prosemirror/tableCellPaste";
import type { Document, Table } from "../types/document";
import { addRow, splitCell } from "../utils/tableOperations";
import { parseDocx } from "./parser";
import { createEmptyDocx, repackDocx } from "./rezip";
import {
  serializeTableCellFormatting,
  serializeTableRowFormatting,
} from "./serializer/tableSerializer";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const X = "urn:property";
const NS = `xmlns:w="${W}" xmlns:x="${X}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const address = { story: OP_STORIES.MAIN, blockId: "20000001" };
const read = (bytes: ArrayBuffer) => parseDocx(bytes, { preloadFonts: false });
const reopen = async (doc: Document) =>
  read(await repackDocx(doc, { bodyAuthority: "model" }));
const tableOf = (doc: Document) =>
  doc.package.document.content.find((b) => b.type === "table") ??
  panic("Missing table");
const fixture = async (rows: string, width = 1) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const grid = '<w:gridCol w:w="1200"/>'.repeat(width);
  zip.set(
    "word/document.xml",
    `<w:document ${NS}><w:body><w:tbl><w:tblGrid>${grid}</w:tblGrid>${rows}</w:tbl><w:sectPr/></w:body></w:document>`,
  );
  return read((await zip.generate()).buffer);
};
const row = (index: number, properties = "") =>
  `<w:tr><w:trPr x:row="r${index}"/><w:tc><w:tcPr x:cell="c${index}">${properties}</w:tcPr><w:p w14:paraId="2000000${index}"><w:r><w:t>c</w:t></w:r></w:p></w:tc></w:tr>`;
const values = (table: Table) =>
  table.rows.map((r) => [
    r.formatting?.preservedAttributes?.[0]?.value,
    ...r.cells.map((c) => c.formatting?.preservedAttributes?.[0]?.value),
  ]);
const editor = (doc: Document) => {
  const prose = toProseDoc(doc);
  return EditorState.create({
    doc: prose,
    selection: TextSelection.create(prose, 4),
  });
};
const command = (state: EditorState, name: string, ...args: unknown[]) => {
  const make =
    singletonManager.getCommand(name) ??
    panic("Missing table command", { name });
  let result = state;
  expect(
    make(...args)(state, (tr) => {
      result = state.apply(tr);
    }),
  ).toBe(true);
  return result;
};
const project = (doc: Document, state: EditorState) =>
  fromProseDoc(state.doc, doc, { stylesheetSource: { type: "package" } });

test("a captured property element replays only under its original prefix", async () => {
  const doc = await fixture(
    row(1, '<w:noWrap w:val="1"/>')
      .replace("/>", '><w:cantSplit w:val="1"/></w:trPr>')
      .replace(
        "<w:tr>",
        '<w:tr xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x">',
      ),
  );
  const first = tableOf(doc).rows.at(0);
  const tr = first?.formatting;
  const tc = first?.cells.at(0)?.formatting;
  if (!tr || !tc) return panic("Missing properties");
  for (const [properties, write] of [
    [tr, () => serializeTableRowFormatting(tr)],
    [tc, () => serializeTableCellFormatting(tc)],
  ] as const) {
    const attr = properties.preservedAttributes?.at(0)?.foreignNamespace;
    if (!attr || properties.sourceXml === undefined)
      return panic("Missing captured attribute");
    expect(write()).toBe(properties.sourceXml);
    properties.sourceXml = properties.sourceXml.replace(
      ' xmlns:x="urn:property"',
      "",
    );
    expect(write()).toBe(properties.sourceXml);
    attr.preferredPrefix = "renamed";
    expect(write()).toContain(" renamed:");
  }
});

test("pasted rows and cells take formatting without source attributes or captures", async () => {
  const source = toProseDoc(await fixture(row(1, "<w:noWrap/>"))).child(0);
  const slice = new Slice(Fragment.from(source), 0, 0);
  const pasted = pastedSliceWithNewTableCells(slice).content.child(0).child(0);
  const cells = pastedCells(slice) ?? panic("Missing pasted cells");
  expect(pasted.attrs["_originalFormatting"]).toEqual({});
  expect(pasted.child(0).attrs["_originalFormatting"]).toEqual({
    noWrap: true,
  });
  expect(cells.rows[0]?.child(0).attrs["_originalFormatting"]).toEqual({
    noWrap: true,
  });
});

test("editor property changes save attributes on their own row and cell", async () => {
  const doc = await fixture(row(1));
  const resized = command(editor(doc), "setRowHeight", 540);
  const updated = command(resized, "setCellVerticalAlign", "bottom");
  const table = tableOf(await reopen(project(doc, updated)));
  expect(values(table)).toEqual([["r1", "c1"]]);
  expect(table.rows[0]?.formatting?.height?.value).toBe(540);
  expect(table.rows[0]?.cells[0]?.formatting?.verticalAlign).toBe("bottom");
});

test("insertion copies the neighbour's appearance without its property attributes", async () => {
  const doc = await fixture(row(1));
  const state = editor(doc);
  const expected = [
    ["r1", "c1"],
    [undefined, undefined],
  ];
  expect(values(addRow(tableOf(doc), 0))).toEqual(expected);
  expect(values(tableOf(project(doc, command(state, "addRowBelow"))))).toEqual(
    expected,
  );
  expect(
    values(tableOf(project(doc, command(state, "addColumnRight")))),
  ).toEqual([["r1", "c1", undefined]]);
  const shape = tableCellShapeFrom({
    neighbour: state.doc.child(0).child(0).child(0),
    columnOffset: 0,
  });
  expect(shape?.cell.attrs["_originalFormatting"]).toEqual({});
});

test("splitting a rectangle keeps each row's own attributes only on the surviving cell", async () => {
  const doc = await fixture(
    row(1, '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>') +
      row(2, '<w:gridSpan w:val="2"/><w:vMerge/>'),
    2,
  );
  const expected = [
    ["r1", "c1", undefined],
    ["r2", "c2", undefined],
  ];
  const split = applyDocumentOps(doc, [
    {
      ...address,
      type: DOCUMENT_OP_TYPES.SPLIT_CELL,
      newBlockIds: ["30000001", "30000002"],
    },
  ]).unwrap();
  expect(values(tableOf(await reopen(split.document)))).toEqual(expected);
  expect(values(splitCell(tableOf(doc), 0, 0))).toEqual(expected);
  expect(
    values(tableOf(project(doc, command(editor(doc), "splitCell")))),
  ).toEqual(expected);
});

test("merge retains the surviving cell's property attributes", async () => {
  const doc = await fixture(
    row(1).replace(
      "</w:tr>",
      '<w:tc><w:tcPr x:cell="other"/><w:p w14:paraId="20000002"/></w:tc></w:tr>',
    ),
    2,
  );
  const merged = applyDocumentOps(doc, [
    {
      ...address,
      type: DOCUMENT_OP_TYPES.MERGE_CELLS,
      top: 0,
      bottom: 1,
      left: 0,
      right: 2,
      newBlockIds: [],
    },
  ]).unwrap();
  expect(values(tableOf(await reopen(merged.document)))).toEqual([
    ["r1", "c1"],
  ]);
});

test("rejecting copied changes after a split restores attributes only on the source", async () => {
  const span = '<w:gridSpan w:val="2"/>';
  const doc = await fixture(
    row(
      1,
      `${span}<w:tcPrChange w:id="7" w:author="A"><w:tcPr x:cell="prior">${span}</w:tcPr></w:tcPrChange>`,
    ),
    2,
  );
  const split = applyDocumentOps(doc, [
    {
      ...address,
      type: DOCUMENT_OP_TYPES.SPLIT_CELL,
      newBlockIds: ["30000001"],
      newIds: { revision: [8] },
    },
  ]).unwrap();
  const resolved = applyDocumentOps(split.document, [
    {
      type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
      story: OP_STORIES.MAIN,
      revisionIds: [7, 8],
      decision: REVISION_DECISIONS.REJECT,
    },
  ]).unwrap();
  expect(values(tableOf(await reopen(resolved.document)))).toEqual([
    ["r1", "prior", undefined],
  ]);
});

test("rebuilt empty property elements retain their attributes", async () => {
  const doc = await fixture(row(1));
  const first = tableOf(doc).rows.at(0);
  const cell = first?.cells.at(0);
  if (!first?.formatting || !cell?.formatting)
    return panic("Missing formatting");
  delete first.formatting.sourceXml;
  delete cell.formatting.sourceXml;
  expect(values(tableOf(await reopen(doc)))).toEqual([["r1", "c1"]]);
});

test("review keeps the selected property snapshot even when it contains only attributes", async () => {
  const doc = await fixture(
    row(1)
      .replace(
        'x:row="r1"/>',
        'x:row="r1"><w:trPrChange w:id="1" w:author="A"><w:trPr x:row="prior row"/></w:trPrChange></w:trPr>',
      )
      .replace(
        "</w:tcPr>",
        '<w:tcPrChange w:id="2" w:author="A"><w:tcPr x:cell="prior cell"/></w:tcPrChange></w:tcPr>',
      ),
  );
  for (const decision of [
    REVISION_DECISIONS.ACCEPT,
    REVISION_DECISIONS.REJECT,
  ]) {
    const resolved = applyDocumentOps(doc, [
      {
        type: DOCUMENT_OP_TYPES.RESOLVE_REVISION,
        story: OP_STORIES.MAIN,
        revisionIds: [1, 2],
        decision,
      },
    ]).unwrap();
    expect(values(tableOf(await reopen(resolved.document)))).toEqual([
      decision === REVISION_DECISIONS.ACCEPT
        ? ["r1", "c1"]
        : ["prior row", "prior cell"],
    ]);
  }
});

test("a style edit preserves attributes on its direct and conditional properties", async () => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  zip.set(
    "word/styles.xml",
    `<w:styles ${NS}><w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:trPr x:row="direct"/><w:tcPr x:cell="direct"/><w:tblStylePr w:type="firstRow"><w:trPr x:row="first"/><w:tcPr x:cell="first"/></w:tblStylePr></w:style></w:styles>`,
  );
  const doc = await read((await zip.generate()).buffer);
  const styleOf = (source: Document) =>
    source.package.styles?.styles.find((s) => s.styleId === "Grid") ??
    panic("Missing table style");
  const style = styleOf(doc);
  for (const owner of [style, ...(style.tblStylePr ?? [])]) {
    owner.trPr = { ...owner.trPr, cantSplit: true };
    owner.tcPr = { ...owner.tcPr, verticalAlign: "bottom" };
  }
  const saved = styleOf(await reopen(doc));
  expect(
    [saved, ...(saved.tblStylePr ?? [])].map(({ trPr, tcPr }) => [
      trPr?.preservedAttributes?.[0]?.value,
      tcPr?.preservedAttributes?.[0]?.value,
      trPr?.cantSplit,
      tcPr?.verticalAlign,
    ]),
  ).toEqual([
    ["direct", "direct", true, "bottom"],
    ["first", "first", true, "bottom"],
  ]);
});

test("a split without authored properties leaves the new cell unformatted", async () => {
  const doc = await fixture(
    '<w:tr><w:tc><w:p w14:paraId="20000001"/></w:tc></w:tr>',
    2,
  );
  const state = editor(doc);
  const cell = state.doc.child(0).child(0).child(0);
  const spanning = state.apply(
    state.tr.setNodeMarkup(2, null, {
      ...cell.attrs,
      colspan: 2,
      _originalFormatting: null,
    }),
  );
  const projected = project(doc, command(spanning, "splitCell"));
  expect(tableOf(projected).rows[0]?.cells).toHaveLength(2);
  expect(
    tableOf(await reopen(projected)).rows[0]?.cells[1]?.formatting,
  ).toBeUndefined();
});

test("split with pending properties keeps distinct revision ownership", async () => {
  const span = '<w:gridSpan w:val="2"/>';
  const doc = await fixture(
    row(
      1,
      `${span}<w:tcPrChange w:id="7" w:author="A"><w:tcPr x:cell="prior">${span}</w:tcPr></w:tcPrChange>`,
    ),
    2,
  );
  const direct = project(doc, command(editor(doc), "splitCell"));
  const ids = (source: Document) =>
    tableOf(source).rows[0]?.cells.map((cell) =>
      cell.propertyChanges?.map((change) => change.info.id),
    );
  expect(ids(direct)).toEqual([[7], undefined]);
  expect(values(tableOf(direct))).toEqual([["r1", "c1", undefined]]);
});
