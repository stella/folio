import { expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";

import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalHarnessCase,
  saveCanonicalHarnessDocument,
} from "../../../../../test/canonicalEditorHarness";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import type { Document, Style } from "../../types/document";
import { toProseDoc } from "./toProseDoc";

const fixture = async (styles: Style[] = []) => {
  const source: Document = {
    package: {
      styles: { styles },
      document: {
        content: [
          {
            type: "paragraph",
            content: [
              { type: "run", content: [{ type: "text", text: "Before" }] },
            ],
          },
          {
            type: "table",
            columnWidths: [3000],
            rows: [
              {
                type: "tableRow",
                cells: [
                  {
                    type: "tableCell",
                    content: [
                      {
                        type: "paragraph",
                        content: [
                          {
                            type: "run",
                            content: [{ type: "text", text: "Header" }],
                          },
                        ],
                      },
                    ],
                  },
                ],
              },
            ],
          },
        ],
      },
    },
  };
  return parseDocx(await createDocx(source), { preloadFonts: false });
};

const open = (source: Document, mode: "editing" | "suggesting") => {
  const c = createCanonicalHarnessCase(source, mode);
  if (c.type !== "ready") throw new TypeError("Canonical editor unavailable");
  const d = c.driver;
  d.dispatch(
    d.state.tr.setSelection(
      TextSelection.create(d.state.doc, d.state.doc.child(0).nodeSize + 4),
    ),
  );
  return d;
};

test.each(["editing", "suggesting"] as const)(
  "%s adds a gallery style with the table edit in one undo",
  async (mode) => {
    const d = open(await fixture(), mode);
    try {
      const before = d.snapshot();
      expect(
        d.execute(
          d.commandManager.requireCommand("applyTableStyle")({
            styleId: "GridTable4-Accent1",
          }),
        ),
      ).toBe(true);
      const cell = d.state.doc.child(1).child(0).child(0);
      expect(cell.attrs["backgroundColor"]).toBe("4472C4");
      expect(
        cell
          .child(0)
          .child(0)
          .marks.map((m) => m.type.name),
      ).toEqual(["bold", "textColor"]);
      const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
      const zip = await ZipArchive.read(bytes);
      const xml = await zip.entry("word/document.xml")?.text();
      expect(xml).not.toMatch(/<w:(?:shd|tcBorders|tcPrChange|color|b)\b/);
      expect(xml?.includes("<w:tblPrChange")).toBe(mode === "suggesting");
      expect(await zip.entry("word/styles.xml")?.text()).toContain(
        'w:styleId="GridTable4-Accent1"',
      );
      expect(d.history.undo()).toBe(true);
      expect(d.snapshot()).toStrictEqual(before);
      expect(d.history.redo()).toBe(true);
      expect(
        d.state.doc.child(1).child(0).child(0).attrs["backgroundColor"],
      ).toBe("4472C4");
      const next = open(await parseDocx(bytes, { preloadFonts: false }), mode);
      try {
        expect(
          next.execute(
            next.commandManager.requireCommand("applyTableStyle")({
              styleId: "PlainTable4",
            }),
          ),
        ).toBe(true);
        const again = await saveCanonicalHarnessDocument(next.snapshot());
        const saved = await parseDocx(again.bytes, { preloadFonts: false });
        expect(saved.package.styles?.styles.map((s) => s.styleId)).toEqual(
          expect.arrayContaining(["GridTable4-Accent1", "PlainTable4"]),
        );
        expect(
          toProseDoc(saved).child(1).child(0).child(0).attrs["backgroundColor"],
        ).toBe("000000");
      } finally {
        next.dispose();
      }
    } finally {
      d.dispose();
    }
  },
);

test("a caller's table style uses a free id beside an existing paragraph style", async () => {
  const d = open(
    await fixture([{ type: "paragraph", styleId: "Custom", name: "Custom" }]),
    "editing",
  );
  try {
    expect(
      d.execute(
        d.commandManager.requireCommand("applyTableStyle")({
          styleId: "Custom",
          conditionals: { firstRow: { backgroundColor: "#234567" } },
        }),
      ),
    ).toBe(true);
    const table = d.state.doc.child(1);
    expect(table.attrs["styleId"]).not.toBe("Custom");
    expect(table.child(0).child(0).attrs["backgroundColor"]).toBe("234567");
    expect(d.snapshot().package.styles?.styles).toContainEqual(
      expect.objectContaining({ styleId: "Custom", type: "paragraph" }),
    );
  } finally {
    d.dispose();
  }
});

test("insert uses TableGrid and another style replaces its borders", async () => {
  const d = open(await fixture(), "editing");
  try {
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 1)));
    const before = d.snapshot();
    expect(
      d.execute(d.commandManager.requireCommand("insertTable")(2, 2)),
    ).toBe(true);
    const table = d.state.doc.child(1);
    expect(table.attrs["styleId"]).toBe("TableGrid");
    expect(table.child(0).child(0).attrs["borders"]).toMatchObject({
      top: { style: "single", color: { auto: true } },
    });
    expect(d.history.undo()).toBe(true);
    expect(d.snapshot()).toStrictEqual(before);
    expect(d.history.redo()).toBe(true);
    d.dispatch(
      d.state.tr.setSelection(
        TextSelection.create(d.state.doc, d.state.doc.child(0).nodeSize + 4),
      ),
    );
    expect(
      d.execute(
        d.commandManager.requireCommand("applyTableStyle")({
          styleId: "TableNormal",
        }),
      ),
    ).toBe(true);
    const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
    expect(
      await (await ZipArchive.read(bytes)).entry("word/document.xml")?.text(),
    ).not.toContain("<w:tcBorders");
  } finally {
    d.dispose();
  }
});

test("insertion uses the document's own TableGrid definition", async () => {
  const d = open(
    await fixture([
      {
        type: "table",
        styleId: "TableGrid",
        tblPr: { borders: { top: { style: "double", size: 12 } } },
      },
    ]),
    "editing",
  );
  try {
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 1)));
    expect(
      d.execute(d.commandManager.requireCommand("insertTable")(2, 2)),
    ).toBe(true);
    expect(
      d.state.doc.child(1).child(0).child(0).attrs["borders"],
    ).toMatchObject({ top: { style: "double", size: 12 } });
    expect(
      d
        .snapshot()
        .package.styles?.styles.filter((s) => s.styleId === "TableGrid"),
    ).toHaveLength(1);
  } finally {
    d.dispose();
  }
});

test("applying a custom preset creates a missing stylesheet", async () => {
  const zip = await ZipArchive.read(await createDocx(await fixture()));
  zip.delete("word/styles.xml");
  const source = await parseDocx(
    (await zip.generate({ compression: "store" })).buffer,
    { preloadFonts: false },
  );
  expect(source.package.styles).toBeUndefined();
  const d = open(source, "editing");
  try {
    const before = d.snapshot();
    expect(
      d.execute(
        d.commandManager.requireCommand("applyTableStyle")({
          styleId: "Custom",
          conditionals: {
            firstRow: {
              bold: true,
              color: "#FFFFFF",
              backgroundColor: "#234567",
            },
          },
        }),
      ),
    ).toBe(true);
    const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
    const saved = await parseDocx(bytes, { preloadFonts: false });
    expect(
      saved.package.styles?.styles.some((s) => s.styleId === "Custom"),
    ).toBe(true);
    expect(
      toProseDoc(saved).child(1).child(0).child(0).attrs["backgroundColor"],
    ).toBe("234567");
    expect(d.history.undo()).toBe(true);
    expect(d.snapshot()).toStrictEqual(before);
  } finally {
    d.dispose();
  }
});
