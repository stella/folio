import { expect, test } from "bun:test";
import { TextSelection } from "prosemirror-state";

import { applyDocumentOps, packageResourcesOpOf } from "@stll/docx-core/ops";
import { ZipArchive } from "@stll/docx-core/zip";

import {
  createCanonicalHarnessCase,
  saveCanonicalHarnessDocument,
} from "../../../../../test/canonicalEditorHarness";
import { parseDocx } from "../../docx/parser";
import { createDocx } from "../../docx/rezip";
import type { Document, Style, TableFormatting } from "../../types/document";
import { toProseDoc } from "./toProseDoc";

const fixture = async (styles: Style[] = [], formatting?: TableFormatting) => {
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
            ...(formatting && { formatting }),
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

test("a missing definition gets a fresh id even when the reference and look already match", async () => {
  const styleId = "GridTable4-Accent1";
  const source = await fixture([], {
    styleId,
    look: {
      firstRow: true,
      lastRow: false,
      firstColumn: false,
      lastColumn: false,
      noHBand: false,
      noVBand: true,
    },
  });
  const d = open(source, "editing");
  try {
    const before = d.snapshot();
    expect(
      d.execute(
        d.commandManager.requireCommand("applyTableStyle")({ styleId }),
      ),
    ).toBe(true);
    expect(d.state.doc.child(1).attrs["styleId"]).not.toBe(styleId);
    expect(d.snapshot().package.styles?.styles).toContainEqual(
      expect.objectContaining({ name: "Grid Table 4 Accent 1", type: "table" }),
    );
    expect(
      d.state.doc.child(1).child(0).child(0).attrs["backgroundColor"],
    ).toBe("4472C4");
    expect(d.history.undo()).toBe(true);
    expect(d.snapshot()).toStrictEqual(before);
  } finally {
    d.dispose();
  }
});

test("three tables reuse a single gallery definition beside a conflicting id and name", async () => {
  const styleId = "GridTable4-Accent1";
  const name = "Grid Table 4 Accent 1";
  const seed = await fixture([{ styleId, name, type: "paragraph" }]);
  const content = seed.package.document.content;
  const source = await parseDocx(
    await createDocx({
      package: {
        ...seed.package,
        document: { content: [...content, ...content, ...content] },
      },
    }),
    { preloadFonts: false },
  );
  const d = open(source, "editing");
  try {
    const before = d.snapshot();
    const apply = d.commandManager.requireCommand("applyTableStyle");
    for (const index of [1, 3, 5]) {
      let at = 4;
      for (let i = 0; i < index; i++) at += d.state.doc.child(i).nodeSize;
      d.dispatch(
        d.state.tr.setSelection(TextSelection.create(d.state.doc, at)),
      );
      expect(d.execute(apply({ styleId }))).toBe(true);
    }
    const after = d.snapshot();
    const tables = after.package.styles?.styles.filter(
      (s) => s.type === "table",
    );
    expect(tables).toHaveLength(1);
    const added = tables?.at(0);
    expect(added?.name).not.toBe(name);
    expect(added?.styleId).not.toBe(styleId);
    for (const index of [1, 3, 5])
      expect(d.state.doc.child(index).attrs["styleId"]).toBe(added?.styleId);
    const remove = packageResourcesOpOf({ before: after, after: before });
    expect(d.history.undo()).toBe(true);
    expect(
      d.state.doc.child(3).child(0).child(0).attrs["backgroundColor"],
    ).toBe("4472C4");
    // A concurrent undo of the first edit would restore the first table
    // before removing the definition. Only the second still refers to it.
    const current = d.snapshot();
    const peerUndo = applyDocumentOps(
      {
        ...current,
        package: {
          ...current.package,
          document: {
            content: [
              ...before.package.document.content.slice(0, 2),
              ...current.package.document.content.slice(2),
            ],
          },
        },
      },
      [remove],
    );
    expect(peerUndo.isErr() && peerUndo.error.message).toBe(
      "A removed package resource is still referenced.",
    );
    const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
    const reopened = await parseDocx(bytes, { preloadFonts: false });
    const next = open(reopened, "editing");
    try {
      let at = 4;
      for (let i = 0; i < 5; i++) at += next.state.doc.child(i).nodeSize;
      next.dispatch(
        next.state.tr.setSelection(TextSelection.create(next.state.doc, at)),
      );
      expect(
        next.execute(
          next.commandManager.requireCommand("applyTableStyle")({ styleId }),
        ),
      ).toBe(true);
      expect(next.state.doc.child(5).attrs["styleId"]).toBe(added?.styleId);
      expect(
        next
          .snapshot()
          .package.styles?.styles.filter((s) => s.type === "table"),
      ).toHaveLength(1);
    } finally {
      next.dispose();
    }
    expect(d.history.undo()).toBe(true);
    expect(d.history.undo()).toBe(true);
    expect(d.snapshot()).toStrictEqual(before);
  } finally {
    d.dispose();
  }
});

test.each([true, false])(
  "insertion keeps cell insets live and on reopen, with default style %s",
  async (hasDefault) => {
    const margins = {
      left: { type: "dxa", value: 240 },
      right: { type: "dxa", value: 240 },
    } as const;
    const source = await fixture(
      hasDefault
        ? [
            {
              type: "table",
              styleId: "NormaleTabelle",
              default: true,
              tblPr: { cellMargins: margins },
            },
          ]
        : [],
    );
    const d = open(source, "editing");
    try {
      d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 1)));
      expect(
        d.execute(d.commandManager.requireCommand("insertTable")(1, 1)),
      ).toBe(true);
      const inset = hasDefault ? 240 : 108;
      expect(d.state.doc.child(1).attrs["cellMargins"]).toMatchObject({
        left: inset,
        right: inset,
      });
      const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
      const saved = await parseDocx(bytes, { preloadFonts: false });
      expect(toProseDoc(saved).child(1).attrs["cellMargins"]).toMatchObject({
        left: inset,
        right: inset,
      });
      const styles = saved.package.styles?.styles;
      expect(styles?.find((s) => s.styleId === "TableGrid")?.basedOn).toBe(
        hasDefault ? "NormaleTabelle" : undefined,
      );
      expect(styles?.filter((s) => s.default)).toHaveLength(hasDefault ? 1 : 0);
      if (hasDefault) {
        d.dispatch(
          d.state.tr.setSelection(
            TextSelection.create(
              d.state.doc,
              d.state.doc.child(0).nodeSize + 4,
            ),
          ),
        );
        expect(
          d.execute(
            d.commandManager.requireCommand("applyTableStyle")({
              styleId: "TableNormal",
            }),
          ),
        ).toBe(true);
        expect(d.state.doc.child(1).attrs["styleId"]).toBe("NormaleTabelle");
      }
    } finally {
      d.dispose();
    }
  },
);

test("insertion reuses a localized built-in by name", async () => {
  const d = open(
    await fixture([
      { type: "table", styleId: "Tabellenraster", name: "TABLE GRID" },
    ]),
    "editing",
  );
  try {
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 1)));
    expect(
      d.execute(d.commandManager.requireCommand("insertTable")(1, 1)),
    ).toBe(true);
    expect(d.state.doc.child(1).attrs["styleId"]).toBe("Tabellenraster");
    expect(d.snapshot().package.styles?.styles).toHaveLength(1);
  } finally {
    d.dispose();
  }
});

test("an explicit TableGrid border keeps the caller's color", async () => {
  const d = open(await fixture(), "editing");
  try {
    expect(
      d.execute(
        d.commandManager.requireCommand("applyTableStyle")({
          styleId: "TableGrid",
          tableBorders: { top: { style: "single", color: { rgb: "C83216" } } },
        }),
      ),
    ).toBe(true);
    expect(
      d.state.doc.child(1).child(0).child(0).attrs["borders"],
    ).toMatchObject({ top: { color: { rgb: "C83216" } } });
  } finally {
    d.dispose();
  }
});

test("the first table style in a file without styles preserves body spacing", async () => {
  const zip = await ZipArchive.read(await createDocx(await fixture()));
  zip.delete("word/styles.xml");
  const source = await parseDocx(
    (await zip.generate({ compression: "store" })).buffer,
    { preloadFonts: false },
  );
  expect(source.package.styles).toBeUndefined();
  const d = open(source, "editing");
  try {
    const before = d.state.doc.child(0).attrs;
    expect(before["spaceAfter"]).toBe(160);
    d.dispatch(d.state.tr.setSelection(TextSelection.create(d.state.doc, 1)));
    expect(
      d.execute(d.commandManager.requireCommand("insertTable")(1, 1)),
    ).toBe(true);
    const { bytes } = await saveCanonicalHarnessDocument(d.snapshot());
    const saved = await parseDocx(bytes, { preloadFonts: false });
    expect(toProseDoc(saved).child(0).attrs).toMatchObject({
      spaceAfter: before["spaceAfter"],
      lineSpacing: before["lineSpacing"],
    });
    expect(
      await (await ZipArchive.read(bytes)).entry("word/styles.xml")?.text(),
    ).not.toContain("<w:docDefaults");
  } finally {
    d.dispose();
  }
});

test.each(["next table", "following paragraph"])(
  "a missing gallery definition targets the first table in a selection ending in the %s",
  async (end) => {
    const styleId = "GridTable4-Accent1";
    const initial = await fixture([], {
      styleId,
      look: {
        firstRow: true,
        lastRow: false,
        firstColumn: false,
        lastColumn: false,
        noHBand: false,
        noVBand: true,
      },
    });
    const content = initial.package.document.content;
    const source = await parseDocx(
      await createDocx({
        package: {
          ...initial.package,
          document: { content: [...content, ...content] },
        },
      }),
      { preloadFonts: false },
    );
    const d = open(source, "editing");
    try {
      const doc = d.state.doc;
      const start = doc.child(0).nodeSize + 4;
      const second = doc.child(0).nodeSize + doc.child(1).nodeSize;
      const stop =
        second + (end === "next table" ? doc.child(2).nodeSize + 4 : 1);
      d.dispatch(
        d.state.tr.setSelection(TextSelection.create(doc, start, stop)),
      );
      expect(
        d.execute(
          d.commandManager.requireCommand("applyTableStyle")({ styleId }),
        ),
      ).toBe(true);
      expect(d.state.doc.child(1).attrs["styleId"]).not.toBe(styleId);
      expect(d.state.doc.child(3).attrs["styleId"]).toBe(styleId);
      expect(
        d.state.doc.child(3).child(0).child(0).attrs["backgroundColor"],
      ).toBeNull();
      expect(d.history.undo()).toBe(true);
      expect(d.state.doc.eq(doc)).toBe(true);
    } finally {
      d.dispose();
    }
  },
);
