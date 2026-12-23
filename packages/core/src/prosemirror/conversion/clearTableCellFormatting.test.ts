import { expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalHarnessCase,
  saveCanonicalHarnessDocument,
} from "../../../../../test/canonicalEditorHarness";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import { parseTable } from "../../docx/tableParser";
import { parseXmlDocument } from "../../docx/xmlParser";
import { toProseDoc } from "./toProseDoc";

const border = '<w:tcBorders><w:left w:val="none"/></w:tcBorders>';
const fill = '<w:shd w:val="clear" w:fill="FF0000"/>';
const direct = border + fill;
const table = (
  rows: string,
) => `<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:tblPr><w:tblStyle w:val="Banner"/><w:tblBorders><w:top w:val="single" w:sz="8"/></w:tblBorders></w:tblPr>
  <w:tblGrid>${rows.includes("<w:gridBefore") ? '<w:gridCol w:w="1000"/>' : ""}<w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl>`;
const row = (
  text: string,
  props: string,
  child = "",
) => `<w:tr><w:tc><w:tcPr>${props}<w:vAlign w:val="bottom"/></w:tcPr>
  <w:p><w:r><w:t>${text}</w:t></w:r></w:p>${child}</w:tc></w:tr>`;
const fixture = async (rows: string) => {
  const xml = parseXmlDocument(table(rows));
  const block = xml && parseTable(xml, null, null, null, null, null);
  if (!block) throw new TypeError("Expected a table");
  return parseDocx(
    await createDocx({
      package: {
        document: { content: [block] },
        styles: {
          styles: [
            {
              type: "table",
              styleId: "Banner",
              name: "Banner",
              tcPr: { shading: { fill: { rgb: "335577" }, pattern: "clear" } },
            },
          ],
        },
      },
    }),
    { preloadFonts: false },
  );
};
const open = async (rows: string, mode: "editing" | "suggesting") => {
  const c = createCanonicalHarnessCase(await fixture(rows), mode);
  if (c.type !== "ready") throw new TypeError("Expected canonical editor");
  const d = c.driver;
  const select = (text: string) => {
    let at = -1;
    d.state.doc.descendants((node, pos) => {
      if (node.isText && node.text === text) at = pos;
    });
    if (at < 0) throw new TypeError("Missing paragraph");
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, at)));
  };
  const clear = () =>
    d.execute(
      d.commandManager.requireCommand("clearTableCellBordersAndFills")(),
    );
  return { d, clear, select };
};

test.each(["editing", "suggesting"] as const)(
  "%s clears direct cell borders and fills across the table including merge continuations",
  async (mode) => {
    const { d, clear, select } = await open(
      row("Start", direct + '<w:vMerge w:val="restart"/>') +
        row("", border + "<w:vMerge/>") +
        row("Last", fill),
      mode,
    );
    try {
      select("Last");
      const before = d.snapshot();
      expect(clear()).toBe(true);
      expect(clear()).toBe(false);
      const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
      const xml = await (
        await ZipArchive.read(bytes)
      )
        .entry("word/document.xml")
        ?.text();
      expect(xml?.match(/<w:tcPrChange\b/g)?.length ?? 0).toBe(
        mode === "suggesting" ? 3 : 0,
      );
      if (mode === "editing") expect(xml).not.toMatch(/<w:(tcBorders|shd)\b/);
      const reopened = await parseDocx(bytes, { preloadFonts: false });
      const block = reopened.package.document.content[0];
      if (block?.type !== "table")
        throw new TypeError("Expected a saved table");
      expect(block.formatting?.borders?.top?.style).toBe("single");
      expect(block.rows).toHaveLength(3);
      for (const r of block.rows) {
        const cell = r.cells[0];
        expect(cell?.formatting?.shading).toBeUndefined();
        expect(cell?.formatting?.borders).toBeUndefined();
        expect(cell?.formatting?.verticalAlign).toBe("bottom");
      }
      for (const doc of [d.state.doc, toProseDoc(reopened)]) {
        const t = doc.child(0);
        expect(t.child(0).child(0).attrs["backgroundColor"]).toBe("335577");
        expect(t.child(2).child(0).attrs["backgroundColor"]).toBe("335577");
      }
      expect(d.history.undo()).toBe(true);
      expect(d.snapshot()).toStrictEqual(before);
      expect(d.history.redo()).toBe(true);
      expect(clear()).toBe(false);
    } finally {
      d.dispose();
    }
  },
);

test("clearing starts at the innermost table and never recurses", async () => {
  const { d, clear, select } = await open(
    row("Outer", direct, table(row("Inner", direct))),
    "editing",
  );
  try {
    select("Inner");
    expect(clear()).toBe(true);
    const outer = () => d.state.doc.child(0).child(0).child(0);
    expect(outer().attrs["backgroundColor"]).toBe("FF0000");
    expect(clear()).toBe(false);
    expect(d.history.undo()).toBe(true);
    select("Outer");
    expect(clear()).toBe(true);
    expect(outer().attrs["backgroundColor"]).toBe("335577");
    expect(outer().child(1).child(0).child(0).attrs["backgroundColor"]).toBe(
      "FF0000",
    );
  } finally {
    d.dispose();
  }
});

test("inherited cell formatting alone creates no edit or history", async () => {
  const { d, clear, select } = await open(row("Only", ""), "editing");
  try {
    select("Only");
    expect(clear()).toBe(false);
    expect(d.refusals).toHaveLength(0);
    expect(d.history.undo()).toBe(false);
  } finally {
    d.dispose();
  }
});

test("an authored cell without a paragraph refuses the entire change", async () => {
  // Loading adds an implied paragraph. An unsaved model may still have none.
  const source = await fixture(
    row("Outer", direct) + row("", direct, table(row("Inner", direct))),
  );
  const block = source.package.document.content[0];
  const cell = block?.type === "table" ? block.rows[1]?.cells[0] : undefined;
  if (!cell) throw new TypeError("Expected nested table");
  cell.content = cell.content.filter((item) => item.type === "table");
  const c = createCanonicalHarnessCase(source, "editing");
  if (c.type !== "ready") throw new TypeError("Expected canonical editor");
  const d = c.driver;
  try {
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 4)));
    const before = d.snapshot();
    expect(
      d.execute(
        d.commandManager.requireCommand("clearTableCellBordersAndFills")(),
      ),
    ).toBe(false);
    expect(d.refusals).toMatchObject([{ condition: "invalidRequest" }]);
    expect(d.snapshot()).toStrictEqual(before);
    expect(d.history.undo()).toBe(false);
  } finally {
    d.dispose();
  }
});

test("clearing reaches a table inside a body text box", async () => {
  const source = await fixture(row("Inside", direct));
  const block = source.package.document.content[0];
  if (block?.type !== "table") throw new TypeError("Expected a table");
  const paragraph = block.rows[0]?.cells[0]?.content[0];
  if (paragraph?.type !== "paragraph")
    throw new TypeError("Expected a paragraph");
  paragraph.paraId = "00000002";
  const c = createCanonicalHarnessCase(
    {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              paraId: "00000001",
              content: [
                {
                  type: "run",
                  content: [
                    {
                      type: "shape",
                      shape: {
                        type: "shape",
                        shapeType: "textBox",
                        id: "1",
                        size: { width: 2000000, height: 800000 },
                        textBody: { content: [block] },
                      },
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    },
    "editing",
  );
  if (c.type !== "ready") throw new TypeError("Expected canonical editor");
  const d = c.driver;
  try {
    let at = -1;
    d.state.doc.descendants((node, pos) => {
      if (node.text === "Inside") at = pos;
    });
    expect(at).toBeGreaterThan(0);
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, at)));
    const before = d.snapshot();
    expect(d.state.doc.resolve(at).node(-1).attrs["backgroundColor"]).toBe(
      "FF0000",
    );
    expect(
      d.execute(
        d.commandManager.requireCommand("clearTableCellBordersAndFills")(),
      ),
    ).toBe(true);
    expect(d.state.doc.resolve(at).node(-1).attrs["backgroundColor"]).not.toBe(
      "FF0000",
    );
    expect(d.history.undo()).toBe(true);
    expect(d.snapshot()).toStrictEqual(before);
  } finally {
    d.dispose();
  }
});
test.each(["clear", "gallery"])(
  "%s skips the omitted slots before the first physical cell",
  async (action) => {
    const { d, select, clear } = await open(
      row("Start", direct).replace(
        "<w:tr>",
        '<w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>',
      ),
      "editing",
    );
    try {
      select("Start");
      expect(
        d.state.doc.child(0).child(0).child(0).attrs["_omittedGridSlot"],
      ).toBe("before");
      const ok =
        action === "clear"
          ? clear()
          : d.execute(
              d.commandManager.requireCommand("applyTableStyle")({
                styleId: "GridTable4-Accent1",
              }),
            );
      expect(ok).toBe(true);
      const tableNode = d.state.doc.child(0);
      if (action === "clear")
        expect(tableNode.child(0).child(1).attrs["backgroundColor"]).toBe(
          "335577",
        );
      else expect(tableNode.attrs["styleId"]).toBe("GridTable4-Accent1");
      expect(d.history.undo()).toBe(true);
    } finally {
      d.dispose();
    }
  },
);

test.each(["clear", "gallery"])(
  "%s addresses the table when its first cell holds only a text box",
  async (action) => {
    const source = await fixture(row("First", direct) + row("Second", direct));
    const block = source.package.document.content[0];
    if (block?.type !== "table") throw new TypeError("Expected a table");
    const first = block.rows[0]?.cells[0]?.content[0];
    if (first?.type !== "paragraph")
      throw new TypeError("Expected a paragraph");
    first.content = [
      {
        type: "run",
        content: [
          {
            type: "shape",
            shape: {
              type: "shape",
              shapeType: "textBox",
              id: "1",
              size: { width: 2000000, height: 800000 },
              textBody: {
                content: [
                  {
                    type: "paragraph",
                    paraId: "0000000F",
                    content: [
                      {
                        type: "run",
                        content: [{ type: "text", text: "Boxed" }],
                      },
                    ],
                  },
                ],
              },
            },
          },
        ],
      },
    ];
    const c = createCanonicalHarnessCase(source, "editing");
    if (c.type !== "ready") throw new TypeError("Expected canonical editor");
    const d = c.driver;
    try {
      expect(d.state.doc.child(0).child(0).child(0).child(0).type.name).toBe(
        "textBox",
      );
      let at = -1;
      d.state.doc.descendants((node, pos) => {
        if (node.text === "Second") at = pos;
      });
      expect(at).toBeGreaterThan(0);
      d.dispatch(
        d.state.tr.setSelection(TextSelection.create(d.state.doc, at)),
      );
      const before = d.snapshot();
      expect(
        d.execute(
          action === "clear"
            ? d.commandManager.requireCommand("clearTableCellBordersAndFills")()
            : d.commandManager.requireCommand("applyTableStyle")({
                styleId: "GridTable4-Accent1",
              }),
        ),
      ).toBe(true);
      const tableNode = d.state.doc.child(0);
      if (action === "clear")
        for (const index of [0, 1])
          expect(tableNode.child(index).child(0).attrs["backgroundColor"]).toBe(
            "335577",
          );
      else expect(tableNode.attrs["styleId"]).toBe("GridTable4-Accent1");
      expect(d.state.doc.textContent).toContain("Boxed");
      expect(d.history.undo()).toBe(true);
      expect(d.snapshot()).toStrictEqual(before);
    } finally {
      d.dispose();
    }
  },
);
