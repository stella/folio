import { describe, expect, test } from "bun:test";
import type { Node as PMNode } from "prosemirror-model";
import { TextSelection } from "prosemirror-state";
import { Transform } from "prosemirror-transform";

import { DEFAULT_TAB_STOP_TWIPS } from "@stll/docx-core/model";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalHarnessCase,
  saveCanonicalHarnessDocument,
} from "../../../../../test/canonicalEditorHarness";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import { parseStyleDefinitions } from "../../docx/styleParser";
import { parseTable } from "../../docx/tableParser";
import { parseXmlDocument } from "../../docx/xmlParser";
import { toFlowBlocks } from "../../layout-bridge/convert/toFlowBlocks";
import { layoutDocument } from "../../layout-engine";
import type {
  TableBlock,
  TableFragment,
  TableMeasure,
} from "../../layout-engine/types";
import type { Document } from "../../types/document";
import { fromProseDoc } from "./fromProseDoc";
import { toProseDoc } from "./toProseDoc";

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

function buildDocumentFromXml(stylesXml: string, tableXml: string): Document {
  const styles = parseStyleDefinitions(stylesXml, null);
  const tableEl = parseXmlDocument(tableXml);
  if (!tableEl) {
    throw new Error("Expected valid table XML");
  }
  const table = parseTable(tableEl, null, null, null, null, null);
  if (!table) {
    throw new Error("Expected parsed table");
  }
  return {
    package: {
      styles,
      document: {
        content: [table],
      },
    },
  };
}

function buildRowsXml(rowCount: number, firstRowTrPrXml = ""): string {
  const rows: string[] = [];
  for (let index = 0; index < rowCount; index++) {
    const trPr = index === 0 ? firstRowTrPrXml : "";
    const label = index === 0 ? "Header" : `Row ${index}`;
    rows.push(
      `<w:tr>${trPr}<w:tc><w:p><w:r><w:t>${label}</w:t></w:r></w:p></w:tc></w:tr>`,
    );
  }
  return rows.join("");
}

function buildUniformTableMeasure(
  block: TableBlock,
  rowHeight: number,
  colWidth = 200,
): TableMeasure {
  const colCount = Math.max(1, block.rows[0]?.cells.length ?? 1);
  const columnWidths = Array.from({ length: colCount }, () => colWidth);
  const totalWidth = colCount * colWidth;
  const rows = block.rows.map((row) => ({
    height: rowHeight,
    cells: row.cells.map(() => ({
      blocks: [],
      width: colWidth,
      height: rowHeight,
    })),
  }));
  return {
    kind: "table",
    rows,
    columnWidths,
    totalWidth,
    totalHeight: rows.length * rowHeight,
  };
}

function layoutTableFragments(doc: Document): {
  tableBlock: TableBlock;
  fragments: TableFragment[];
} {
  const pmDoc = toProseDoc(doc, {
    ...(doc.package.styles ? { styles: doc.package.styles } : {}),
  });
  const blocks = toFlowBlocks(pmDoc, {
    ...(doc.package.styles ? { styles: doc.package.styles } : {}),
  });
  const tableBlock = blocks.find(
    (block): block is TableBlock => block.kind === "table",
  );
  if (!tableBlock) {
    throw new Error("Expected a TableBlock");
  }
  const measure = buildUniformTableMeasure(tableBlock, 50);
  const layout = layoutDocument([tableBlock], [measure], {
    pageSize: { w: 600, h: 200 },
    margins: { top: 20, right: 20, bottom: 20, left: 20 },
  });
  const fragments = layout.pages.flatMap((page) =>
    page.fragments.filter(
      (fragment): fragment is TableFragment => fragment.kind === "table",
    ),
  );
  return { tableBlock, fragments };
}

describe("repeating table headers inherited from table styles", () => {
  const repeatingFirstRowStyleXml = `
    <w:styles ${W_NS}>
      <w:style w:type="table" w:styleId="GridWithRepeatingHeader">
        <w:name w:val="Grid With Repeating Header"/>
        <w:tblStylePr w:type="firstRow">
          <w:trPr><w:tblHeader/></w:trPr>
        </w:tblStylePr>
      </w:style>
    </w:styles>
  `;

  test("repeats first row across pages when w:tblLook val=0420 enables style firstRow tblHeader", () => {
    const doc = buildDocumentFromXml(
      repeatingFirstRowStyleXml,
      `<w:tbl ${W_NS}>
        <w:tblPr>
          <w:tblStyle w:val="GridWithRepeatingHeader"/>
          <w:tblLook w:val="0420"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(6)}
      </w:tbl>`,
    );

    const pmDoc = toProseDoc(doc, {
      ...(doc.package.styles ? { styles: doc.package.styles } : {}),
    });
    const tableNode = pmDoc.firstChild;
    expect(tableNode?.child(0).attrs["isHeader"]).toBe(true);
    expect(tableNode?.child(0).attrs["_resolvedHeader"]).toBe(true);
    expect(tableNode?.child(1).attrs["isHeader"]).toBe(false);
    expect(tableNode?.child(1).attrs["_resolvedHeader"]).toBeNull();

    // Saving back must not materialize inherited tblHeader as direct row formatting.
    const roundTripped = fromProseDoc(pmDoc, doc, {
      stylesheetSource: { type: "package" },
    });
    const savedTable = roundTripped.package.document.content.at(0);
    expect(savedTable?.type).toBe("table");
    if (savedTable?.type !== "table") {
      return;
    }
    expect(savedTable.rows[0]?.formatting?.header).toBeUndefined();

    // Layout repeats row 0 on every continuation page.
    const { tableBlock, fragments } = layoutTableFragments(doc);
    expect(tableBlock.rows[0]?.isHeader).toBe(true);
    expect(tableBlock.rows[1]?.isHeader).toBeUndefined();
    expect(fragments).toHaveLength(3);
    expect(fragments[0]?.headerRowCount).toBeUndefined();
    expect(fragments[1]?.headerRowCount).toBe(1);
    expect(fragments[2]?.headerRowCount).toBe(1);
  });

  test("respects explicit direct w:tblHeader w:val=0 override on the first row", () => {
    const doc = buildDocumentFromXml(
      repeatingFirstRowStyleXml,
      `<w:tbl ${W_NS}>
        <w:tblPr>
          <w:tblStyle w:val="GridWithRepeatingHeader"/>
          <w:tblLook w:val="0420"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(6, '<w:trPr><w:tblHeader w:val="0"/></w:trPr>')}
      </w:tbl>`,
    );

    const pmDoc = toProseDoc(doc, {
      ...(doc.package.styles ? { styles: doc.package.styles } : {}),
    });
    const tableNode = pmDoc.firstChild;
    expect(tableNode?.child(0).attrs["isHeader"]).toBe(false);
    expect(tableNode?.child(0).attrs["_resolvedHeader"]).toBe(true);

    const roundTripped = fromProseDoc(pmDoc, doc, {
      stylesheetSource: { type: "package" },
    });
    const savedTable = roundTripped.package.document.content.at(0);
    expect(savedTable?.type).toBe("table");
    if (savedTable?.type !== "table") {
      return;
    }
    expect(savedTable.rows[0]?.formatting?.header).toBe(false);

    const { tableBlock, fragments } = layoutTableFragments(doc);
    expect(tableBlock.rows[0]?.isHeader).toBeUndefined();
    expect(fragments).toHaveLength(2);
    expect(fragments[1]?.headerRowCount).toBeUndefined();
  });

  test("does not repeat when w:tblLook disables firstRow", () => {
    const doc = buildDocumentFromXml(
      repeatingFirstRowStyleXml,
      `<w:tbl ${W_NS}>
        <w:tblPr>
          <w:tblStyle w:val="GridWithRepeatingHeader"/>
          <w:tblLook w:val="0420" w:firstRow="0"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(6)}
      </w:tbl>`,
    );

    const { tableBlock, fragments } = layoutTableFragments(doc);
    expect(tableBlock.rows[0]?.isHeader).toBeUndefined();
    expect(fragments).toHaveLength(2);
    expect(fragments[1]?.headerRowCount).toBeUndefined();
  });

  test("does not repeat when style firstRow defines visual formatting without w:tblHeader", () => {
    const visualOnlyStyleXml = `
      <w:styles ${W_NS}>
        <w:style w:type="table" w:styleId="VisualOnlyHeader">
          <w:name w:val="Visual Only Header"/>
          <w:tblStylePr w:type="firstRow">
            <w:tcPr><w:shd w:val="clear" w:fill="DDDDDD"/></w:tcPr>
          </w:tblStylePr>
        </w:style>
      </w:styles>
    `;
    const doc = buildDocumentFromXml(
      visualOnlyStyleXml,
      `<w:tbl ${W_NS}>
        <w:tblPr>
          <w:tblStyle w:val="VisualOnlyHeader"/>
          <w:tblLook w:val="0420"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(6)}
      </w:tbl>`,
    );

    const { tableBlock, fragments } = layoutTableFragments(doc);
    expect(tableBlock.rows[0]?.isHeader).toBeUndefined();
    expect(fragments).toHaveLength(2);
    expect(fragments[1]?.headerRowCount).toBeUndefined();
  });

  test("inherits firstRow tblHeader through basedOn table style chains and style tblLook", () => {
    const inheritedStylesXml = `
      <w:styles ${W_NS}>
        <w:style w:type="table" w:styleId="BaseRepeatingTable">
          <w:name w:val="Base Repeating Table"/>
          <w:tblPr><w:tblLook w:val="0420"/></w:tblPr>
          <w:tblStylePr w:type="firstRow">
            <w:trPr><w:tblHeader/></w:trPr>
          </w:tblStylePr>
        </w:style>
        <w:style w:type="table" w:styleId="DerivedRepeatingTable">
          <w:name w:val="Derived Repeating Table"/>
          <w:basedOn w:val="BaseRepeatingTable"/>
        </w:style>
      </w:styles>
    `;
    const doc = buildDocumentFromXml(
      inheritedStylesXml,
      `<w:tbl ${W_NS}>
        <w:tblPr>
          <w:tblStyle w:val="DerivedRepeatingTable"/>
        </w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(6)}
      </w:tbl>`,
    );

    const { tableBlock, fragments } = layoutTableFragments(doc);
    expect(tableBlock.rows[0]?.isHeader).toBe(true);
    expect(fragments).toHaveLength(3);
    expect(fragments[1]?.headerRowCount).toBe(1);
    expect(fragments[2]?.headerRowCount).toBe(1);
  });
});

test("row heights use the whole declaration from the direct, conditional or base style", () => {
  const doc = buildDocumentFromXml(
    `<w:styles ${W_NS}><w:style w:type="table" w:styleId="Sized">
      <w:trPr><w:trHeight w:val="600" w:hRule="atLeast"/></w:trPr>
      <w:tblStylePr w:type="firstRow"><w:trPr><w:trHeight w:val="900" w:hRule="exact"/></w:trPr></w:tblStylePr>
    </w:style></w:styles>`,
    `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="Sized"/><w:tblLook w:val="0420"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
      ${buildRowsXml(2)}${buildRowsXml(1, '<w:trPr><w:trHeight w:val="300"/></w:trPr>')}
    </w:tbl>`,
  );
  const { tableBlock } = layoutTableFragments(doc);
  expect(
    tableBlock.rows.map(({ height, heightRule }) => [height, heightRule]),
  ).toEqual([
    [60, "exact"],
    [40, "atLeast"],
    [20, undefined],
  ]);
});

test("clearing a direct height restores the style without saving it on the row", () => {
  const doc = buildDocumentFromXml(
    `<w:styles ${W_NS}>
      <w:style w:type="table" w:styleId="Parent"><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr></w:style>
      <w:style w:type="table" w:styleId="Child"><w:basedOn w:val="Parent"/><w:trPr><w:trHeight w:val="750"/></w:trPr></w:style>
    </w:styles>`,
    `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="Child"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
      ${buildRowsXml(1, '<w:trPr><w:trHeight w:val="300" w:hRule="atLeast"/></w:trPr>')}
    </w:tbl>`,
  );
  const styles = doc.package.styles;
  if (!styles) return expect.unreachable("expected styles");
  const pm = toProseDoc(doc, { styles });
  const cleared = new Transform(pm)
    .setNodeAttribute(1, "height", null)
    .setNodeAttribute(1, "heightRule", null).doc;
  const block = toFlowBlocks(cleared, { styles }).find(
    (b) => b.kind === "table",
  );
  expect(block?.rows.at(0)?.height).toBe(50);
  expect(block?.rows.at(0)?.heightRule).toBeUndefined();
  const saved = fromProseDoc(cleared, doc, {
    stylesheetSource: { type: "package" },
  });
  const table = saved.package.document.content.at(0);
  if (table?.type !== "table") return expect.unreachable("expected table");
  expect(table.rows.at(0)?.formatting?.height).toBeUndefined();
});

for (const reset of [
  'w:val="0" w:hRule="exact"',
  'w:hRule="auto"',
  'w:val="0"',
  'w:val="0" w:hRule="auto"',
]) {
  test.each(["child", "grandchild", "conditional", "row"])(
    "%s height reset overrides a fixed style with " + reset,
    (owner) => {
      const properties = `<w:trPr><w:trHeight ${reset}/></w:trPr>`;
      const doc = buildDocumentFromXml(
        `<w:styles ${W_NS}>
        <w:style w:type="table" w:styleId="Parent"><w:trPr><w:trHeight w:val="900" w:hRule="exact"/></w:trPr></w:style>
        <w:style w:type="table" w:styleId="Child"><w:basedOn w:val="Parent"/>
        ${owner === "child" || owner === "grandchild" ? properties : ""}
        ${owner === "conditional" ? `<w:tblStylePr w:type="firstRow">${properties}</w:tblStylePr>` : ""}
        </w:style>
        <w:style w:type="table" w:styleId="Grandchild"><w:basedOn w:val="Child"/></w:style>
      </w:styles>`,
        `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="${owner === "grandchild" ? "Grandchild" : "Child"}"/><w:tblLook w:val="0420"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        ${buildRowsXml(1, owner === "row" ? properties : "")}
      </w:tbl>`,
      );
      const pm = toProseDoc(doc, {
        ...(doc.package.styles ? { styles: doc.package.styles } : {}),
      });
      const attrs = pm.child(0).child(0).attrs;
      expect(attrs["height"]).toBeNull();
      expect(attrs["_resolvedHeight"]).toBeNull();
      const row = layoutTableFragments(doc).tableBlock.rows.at(0);
      expect(row).toBeDefined();
      expect(row?.height).toBeUndefined();
      expect(row?.heightRule).toBeUndefined();
    },
  );
}

test("a zero editor height cannot impose a fixed row", () => {
  const doc = buildDocumentFromXml(
    `<w:styles ${W_NS}/>`,
    `<w:tbl ${W_NS}><w:tblGrid><w:gridCol/></w:tblGrid>${buildRowsXml(1)}</w:tbl>`,
  );
  const pm = new Transform(toProseDoc(doc))
    .setNodeAttribute(1, "height", 0)
    .setNodeAttribute(1, "heightRule", "exact").doc;
  const block = toFlowBlocks(pm).find((b) => b.kind === "table");
  expect(block).toBeDefined();
  expect(block?.rows.at(0)?.height).toBeUndefined();
  expect(block?.rows.at(0)?.heightRule).toBeUndefined();
});

test.each(["editing", "suggesting"] as const)(
  "%s keeps document table styling inherited through apply, save and undo",
  async (mode) => {
    const source = buildDocumentFromXml(
      `<w:styles ${W_NS}>
        <w:style w:type="table" w:styleId="Plain"/>
        <w:style w:type="table" w:styleId="Banner">
          <w:tblStylePr w:type="firstRow">
            <w:pPr><w:spacing w:before="240"/></w:pPr>
            <w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>
            <w:tcPr><w:tcBorders><w:bottom w:val="single" w:sz="8"/></w:tcBorders><w:shd w:val="clear" w:fill="234567"/></w:tcPr>
          </w:tblStylePr>
        </w:style>
      </w:styles>`,
      `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="Plain"/></w:tblPr>
        <w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc>
          <w:tc><w:tcPr><w:shd w:val="clear" w:fill="CC5500"/></w:tcPr><w:p/></w:tc>
        </w:tr>
      </w:tbl>`,
    );
    const document = await parseDocx(await createDocx(source), {
      preloadFonts: false,
    });
    const created = createCanonicalHarnessCase(document, mode);
    if (created.type !== "ready")
      throw new TypeError("Canonical editor unavailable");
    const { driver } = created;
    const check = (doc: PMNode) => {
      const row = doc.child(0).child(0);
      const cell = row.child(0);
      const paragraph = cell.child(0);
      expect(cell.attrs["backgroundColor"]).toBe("234567");
      expect(cell.attrs["borders"]).toMatchObject({
        bottom: { style: "single", size: 8 },
      });
      expect(row.child(1).attrs["backgroundColor"]).toBe("CC5500");
      expect(paragraph.attrs["spaceBefore"]).toBe(240);
      expect(paragraph.child(0).marks.map((m) => m.toJSON())).toMatchObject([
        { type: "bold" },
        { type: "textColor", attrs: { rgb: "FFFFFF" } },
      ]);
    };
    try {
      const before = driver.snapshot();
      driver.dispatch(
        driver.state.tr.setSelection(TextSelection.create(driver.state.doc, 4)),
      );
      const apply = driver.commandManager.requireCommand("applyTableStyle");
      expect(
        driver.execute(
          apply({
            styleId: "Banner",
            look: { firstRow: true, noVBand: true },
            conditionals: {
              firstRow: {
                backgroundColor: "234567",
                borders: { bottom: { style: "single", size: 8 } },
              },
            },
          }),
        ),
      ).toBe(true);
      check(driver.state.doc);
      const { bytes } = await saveCanonicalHarnessDocument(driver.snapshot());
      const xml = await (
        await ZipArchive.read(bytes)
      )
        .entry("word/document.xml")
        ?.text();
      expect(xml).toContain('w:val="Banner"');
      expect(xml).toContain('w:firstRow="1"');
      expect(xml).toContain("CC5500");
      expect(xml).not.toContain("234567");
      expect(xml).not.toMatch(/<w:(?:tcBorders|tcPrChange|color|b|spacing)\b/);
      expect(xml?.includes("<w:tblPrChange")).toBe(mode === "suggesting");
      check(toProseDoc(await parseDocx(bytes, { preloadFonts: false })));
      expect(driver.history.undo()).toBe(true);
      expect(driver.snapshot()).toStrictEqual(before);
    } finally {
      driver.dispose();
    }
  },
);

test.each([undefined, false, true])(
  "table paragraph properties cascade with overrideTableStyleFontSizeAndJustification=%s",
  async (override) => {
    const source = buildDocumentFromXml(
      `<w:styles ${W_NS}>
      <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:left="140"/></w:pPr></w:pPrDefault></w:docDefaults>
      <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:jc w:val="left"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="End"><w:pPr><w:jc w:val="right"/></w:pPr></w:style>
      <w:style w:type="table" w:styleId="Banner">
        <w:pPr><w:ind w:left="220"/><w:keepNext/></w:pPr>
        <w:tblStylePr w:type="firstRow"><w:pPr>
          <w:pBdr><w:bottom w:val="single" w:sz="8"/></w:pBdr>
          <w:ind w:left="360"/><w:jc w:val="center"/>
        </w:pPr></w:tblStylePr>
      </w:style>
    </w:styles>`,
      `<w:tbl ${W_NS}><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
      <w:tr><w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p>
      <w:p><w:pPr><w:pStyle w:val="End"/></w:pPr></w:p>
      <w:p><w:pPr><w:keepNext w:val="0"/><w:ind w:left="100"/><w:jc w:val="left"/></w:pPr></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Body</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>`,
    );
    if (override !== undefined)
      source.package.settings = {
        defaultTabStop: DEFAULT_TAB_STOP_TWIPS,
        overrideTableStyleFontSizeAndJustification: override,
      };
    const document = await parseDocx(await createDocx(source), {
      preloadFonts: false,
    });
    const c = createCanonicalHarnessCase(document, "editing");
    if (c.type !== "ready") throw new TypeError("Expected canonical editor");
    const { driver } = c;
    const check = (doc: PMNode, repeated: boolean, restyled = false) => {
      const table = doc.child(0);
      const cell = table.child(0).child(0);
      const header = {
        indentLeft: 360,
        keepNext: true,
        alignment: override ? "left" : "center",
        borders: { bottom: { style: "single", size: 8 } },
      };
      expect(cell.child(0).attrs).toMatchObject(header);
      expect(cell.child(1).attrs["alignment"]).toBe(
        restyled ? header.alignment : "right",
      );
      expect(cell.child(2).attrs).toMatchObject({
        indentLeft: 100,
        keepNext: false,
        alignment: "left",
      });
      expect(table.child(1).child(0).child(0).attrs).toMatchObject(
        repeated
          ? header
          : { indentLeft: 220, keepNext: true, alignment: "left" },
      );
    };
    try {
      const before = driver.snapshot();
      driver.dispatch(
        driver.state.tr.setSelection(TextSelection.create(driver.state.doc, 4)),
      );
      expect(
        driver.execute(
          driver.commandManager.requireCommand("applyTableStyle")({
            styleId: "Banner",
          }),
        ),
      ).toBe(true);
      check(driver.state.doc, false);
      expect(
        driver.execute(driver.commandManager.requireCommand("addRowBelow")()),
      ).toBe(true);
      const inserted = (doc: PMNode) =>
        doc.child(0).child(1).child(0).child(0).attrs[
          "_styleResolvedFormatting"
        ];
      const live = inserted(driver.state.doc);
      expect(live).toMatchObject({ indentLeft: 220 });
      const saved = await saveCanonicalHarnessDocument(driver.snapshot());
      expect(
        inserted(
          toProseDoc(await parseDocx(saved.bytes, { preloadFonts: false })),
        ),
      ).toEqual(live);
      expect(driver.history.undo()).toBe(true);
      const second = driver.state.doc.child(0).child(0).nodeSize + 4;
      driver.dispatch(
        driver.state.tr.setSelection(
          TextSelection.create(driver.state.doc, second),
        ),
      );
      expect(
        driver.execute(
          driver.commandManager.requireCommand("toggleHeaderRow")(),
        ),
      ).toBe(true);
      check(driver.state.doc, true);
      const next =
        driver.state.doc.child(0).child(0).child(0).child(0).nodeSize + 4;
      driver.dispatch(
        driver.state.tr.setSelection(
          TextSelection.create(driver.state.doc, next),
        ),
      );
      expect(
        driver.execute(
          driver.commandManager.requireCommand("applyStyle")("Normal"),
        ),
      ).toBe(true);
      check(driver.state.doc, true, true);
      const { bytes } = await saveCanonicalHarnessDocument(driver.snapshot());
      const zip = await ZipArchive.read(bytes);
      const xml = await zip.entry("word/document.xml")?.text();
      expect(xml).not.toMatch(/<w:pBdr|w:left="(?:220|360)"|w:val="center"/u);
      const reopened = await parseDocx(bytes, { preloadFonts: false });
      expect(
        reopened.package.settings?.overrideTableStyleFontSizeAndJustification,
      ).toBe(override);
      check(toProseDoc(reopened), true, true);
      expect(driver.history.undo()).toBe(true);
      check(driver.state.doc, true);
      expect(driver.history.undo()).toBe(true);
      check(driver.state.doc, false);
      expect(driver.history.undo()).toBe(true);
      expect(driver.snapshot()).toStrictEqual(before);
    } finally {
      driver.dispose();
    }
  },
);

test.each([false, true])(
  "default start yields to table alignment with bidi=%s",
  (rtl) => {
    const source = buildDocumentFromXml(
      `<w:styles ${W_NS}>
    <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:jc w:val="start"/></w:pPr></w:style>
    <w:style w:type="table" w:styleId="Banner"><w:pPr><w:jc w:val="center"/></w:pPr></w:style>
   </w:styles>`,
      `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="Banner"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
   <w:tr><w:tc><w:p><w:pPr><w:bidi w:val="${rtl ? 1 : 0}"/></w:pPr></w:p></w:tc></w:tr></w:tbl>`,
    );
    const paragraph = toProseDoc(source).child(0).child(0).child(0).child(0);
    expect(paragraph.attrs["alignment"]).toBe("center");
    expect(paragraph.attrs["direction"]).toEqual({
      source: "manual",
      value: rtl ? "rtl" : "ltr",
    });
  },
);

test("table styles do not assign paragraph numbering or outline levels", () => {
  const source = buildDocumentFromXml(
    `<w:styles ${W_NS}>
    <w:style w:type="table" w:styleId="Banner"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>
     <w:tblStylePr w:type="firstRow"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:tblStylePr></w:style>
   </w:styles>`,
    `<w:tbl ${W_NS}><w:tblPr><w:tblStyle w:val="Banner"/><w:tblLook w:firstRow="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
   <w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`,
  );
  const paragraph = toProseDoc(source).child(0).child(0).child(0).child(0);
  expect(paragraph.attrs).toMatchObject({
    numPrFromStyle: null,
    outlineLevel: null,
  });
});
