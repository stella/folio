/**
 * The snapshot's cost, and the table coordinates that pay for it.
 *
 * `createFolioAIEditSnapshot` walks the document once. Every fact it needs
 * about a block's surroundings — the row that hides it, the cell it sits in —
 * is on the path the walk already took, so it never resolves a position.
 * `doc.resolve` re-descends from the root and finds each level's child by
 * scanning that level's fragment from index 0, so one resolve per block is
 * O(blocks^2) on a flat document. The guard below is the invariant rather than
 * a stopwatch: the snapshot may not resolve at all.
 */

import { describe, expect, test } from "bun:test";
import { type Node as PMNode, Schema } from "prosemirror-model";

import {
  paragraphNumberingFromSlots,
  paragraphNumberingReference,
} from "@stll/docx-core/model";

import { expectParagraphBlock } from "../../../../test/paragraphBlock";
import { compareContent } from "../compare/content";
import type { RunStyleResolver } from "../prosemirror/runStyleFormatting";
import { schema as folioSchema } from "../prosemirror/schema";
import { createStyleResolver } from "../prosemirror/styles/styleResolver";
import { resolveSequentialBlockAnchor } from "./blockRange";
import type { CleanTextStructuralBoundary } from "./clean-text";
import {
  createFolioAIEditSnapshot,
  createFolioAIEditSnapshotWithStyleResolver,
  folioStoryTables,
  hashFolioAIBlockStructuralBoundaries,
  hashFolioAIBlockText,
  isFolioAIContentBlock,
  projectFolioAIBlockStructuralBoundaries,
  remapFolioAIEditSnapshotStyleReferences,
  sourceDocumentOf,
  storyTablesOf,
  styleResolverOf,
} from "./snapshot";

const schema = new Schema({
  nodes: {
    doc: { content: "block+" },
    paragraph: {
      group: "block",
      content: "inline*",
      attrs: { paraId: { default: null } },
    },
    text: { group: "inline" },
    table: { content: "tableRow+", group: "block", tableRole: "table" },
    tableRow: {
      content: "tableCell+",
      tableRole: "row",
      attrs: { hidden: { default: false } },
    },
    tableCell: {
      content: "block+",
      tableRole: "cell",
      attrs: {
        colspan: { default: 1 },
        rowspan: { default: 1 },
        colwidth: { default: null },
      },
    },
  },
});

const paragraph = (text: string): PMNode =>
  schema.node(
    "paragraph",
    { paraId: null },
    text.length === 0 ? [] : [schema.text(text)],
  );

const cell = (content: PMNode[]): PMNode =>
  schema.node("tableCell", null, content);

const row = (cells: PMNode[], hidden = false): PMNode =>
  schema.node("tableRow", { hidden }, cells);

const table = (rows: PMNode[]): PMNode => schema.node("table", null, rows);

/**
 * Make the document refuse to resolve a position, so a snapshot that reaches
 * for one fails here instead of quietly reintroducing the quadratic term.
 */
const refusingToResolve = (doc: PMNode): PMNode => {
  Object.defineProperty(doc, "resolve", {
    configurable: true,
    value: () => {
      throw new Error(
        "The snapshot resolved a position; walk the document instead.",
      );
    },
  });
  return doc;
};

describe("createFolioAIEditSnapshot", () => {
  test("keeps structural projection and hashing at the same fixed point", () => {
    type BoundaryOptions = Pick<
      CleanTextStructuralBoundary,
      "clear" | "offset" | "presentInCleanView"
    >;
    const boundary = ({
      offset,
      presentInCleanView,
      clear,
    }: BoundaryOptions): CleanTextStructuralBoundary => ({
      type: "pageBreakRun",
      offset,
      from: offset + 1,
      to: offset + 2,
      ...(clear !== undefined ? { clear } : {}),
      presentInCleanView,
    });
    const emptyCleanProjection = { structuralBoundaries: [] };
    const deletionOnlyCleanProjection = {
      structuralBoundaries: [
        boundary({ offset: 1, presentInCleanView: false, clear: "all" }),
      ],
    };
    const cleanProjections = [
      emptyCleanProjection,
      deletionOnlyCleanProjection,
      {
        structuralBoundaries: [
          boundary({ offset: 1, presentInCleanView: true }),
        ],
      },
      {
        structuralBoundaries: [
          boundary({ offset: 1, presentInCleanView: true, clear: "none" }),
          boundary({ offset: 1, presentInCleanView: false, clear: "left" }),
          boundary({ offset: 4, presentInCleanView: true, clear: "right" }),
        ],
      },
    ];

    for (const cleanProjection of cleanProjections) {
      const projected =
        projectFolioAIBlockStructuralBoundaries(cleanProjection);
      expect(projectFolioAIBlockStructuralBoundaries(cleanProjection)).toEqual(
        projected,
      );
      expect(hashFolioAIBlockStructuralBoundaries(cleanProjection)).toBe(
        hashFolioAIBlockText(JSON.stringify(projected)),
      );
    }

    const empty = projectFolioAIBlockStructuralBoundaries(emptyCleanProjection);
    const deletionOnly = projectFolioAIBlockStructuralBoundaries(
      deletionOnlyCleanProjection,
    );
    expect(empty).toBe(deletionOnly);
    expect(Object.isFrozen(empty)).toBe(true);
  });

  test("locates a block in a table inside a table", () => {
    const nested = table([
      row([cell([paragraph("nested first"), paragraph("nested second")])]),
    ]);
    const doc = schema.node("doc", null, [
      paragraph("opening"),
      table([
        row([cell([paragraph("r0c0")]), cell([paragraph("r0c1")])]),
        row([
          cell([paragraph("r1c0")]),
          cell([paragraph("before nested"), nested]),
        ]),
      ]),
      paragraph("closing"),
    ]);

    const { blocks } = createFolioAIEditSnapshot(doc);

    expect(blocks.map(({ text }) => text)).toEqual([
      "opening",
      "r0c0",
      "r0c1",
      "r1c0",
      "before nested",
      "nested first",
      "nested second",
      "closing",
    ]);
    expect(blocks.at(0)?.table).toBeUndefined();
    expect(blocks.at(-1)?.table).toBeUndefined();
    expect(blocks.at(2)?.table).toEqual({
      outerTableIndex: 0,
      tableIndex: 0,
      rowIndex: 0,
      cellIndex: 1,
      gridColumnIndex: 1,
      columnSpan: 1,
      rowSpan: 1,
      paragraphIndex: 0,
    });
    // The nested table is the second table in document order, and its own
    // coordinates are relative to itself, not to the table containing it.
    // The nested table's own index, with the outer table it belongs to.
    expect(blocks.at(5)?.table).toEqual({
      outerTableIndex: 0,
      tableIndex: 1,
      rowIndex: 0,
      cellIndex: 0,
      gridColumnIndex: 0,
      columnSpan: 1,
      rowSpan: 1,
      paragraphIndex: 0,
    });
    expect(blocks.at(6)?.table).toEqual({
      outerTableIndex: 0,
      tableIndex: 1,
      rowIndex: 0,
      cellIndex: 0,
      gridColumnIndex: 0,
      columnSpan: 1,
      rowSpan: 1,
      paragraphIndex: 1,
    });
  });

  test("derives grid coordinates and spans independently of physical cell indexes", () => {
    const doc = schema.node("doc", null, [
      table([
        row([
          schema.node("tableCell", { colspan: 2, rowspan: 1, colwidth: null }, [
            paragraph("merged"),
          ]),
          cell([paragraph("right")]),
        ]),
        row([
          cell([paragraph("left")]),
          cell([paragraph("middle")]),
          cell([paragraph("lower right")]),
        ]),
      ]),
    ]);

    const { blocks } = createFolioAIEditSnapshot(doc);

    expect(blocks.find(({ text }) => text === "merged")?.table).toMatchObject({
      cellIndex: 0,
      gridColumnIndex: 0,
      columnSpan: 2,
    });
    expect(blocks.find(({ text }) => text === "right")?.table).toMatchObject({
      cellIndex: 1,
      gridColumnIndex: 2,
      columnSpan: 1,
    });
  });

  test("omits a hidden row's text, including a nested table inside it", () => {
    const doc = schema.node("doc", null, [
      table([
        row([cell([paragraph("visible")])]),
        row(
          [
            cell([
              paragraph("hidden"),
              table([row([cell([paragraph("hidden nested")])])]),
            ]),
          ],
          true,
        ),
      ]),
    ]);

    expect(
      createFolioAIEditSnapshot(doc).blocks.map(({ text }) => text),
    ).toEqual(["visible"]);
  });

  test("resolves no positions, so its cost stays linear in block count", () => {
    const rows = Array.from({ length: 40 }, (_unused, index) =>
      row([
        cell([paragraph(`row ${String(index)} left`)]),
        cell([paragraph(`row ${String(index)} right`)]),
      ]),
    );
    const paragraphs = Array.from({ length: 200 }, (_unused, index) =>
      paragraph(`body paragraph ${String(index)}`),
    );
    const doc = refusingToResolve(
      schema.node("doc", null, [...paragraphs, table(rows), ...paragraphs]),
    );

    expect(createFolioAIEditSnapshot(doc).blocks).toHaveLength(480);
  });

  test("collects blocks and tables in one whole-document walk", () => {
    const doc = schema.node("doc", null, [
      paragraph("opening"),
      table([row([cell([paragraph("table cell")])])]),
      paragraph("closing"),
    ]);
    const walk = doc.descendants.bind(doc);
    let wholeDocumentWalks = 0;
    Object.defineProperty(doc, "descendants", {
      configurable: true,
      value: (callback: Parameters<PMNode["descendants"]>[0]) => {
        wholeDocumentWalks += 1;
        return walk(callback);
      },
    });

    const snapshot = createFolioAIEditSnapshot(doc);

    expect(wholeDocumentWalks).toBe(1);
    expect(
      storyTablesOf(snapshot).map(({ index, node }) => ({
        index,
        text: node.textContent,
      })),
    ).toEqual([{ index: 0, text: "table cell" }]);
  });

  test("keeps the direct and snapshot table censuses identical across nested and hidden rows", () => {
    const visibleNested = table([row([cell([paragraph("visible nested")])])]);
    const hiddenNested = table([row([cell([paragraph("hidden nested")])])]);
    const doc = schema.node("doc", null, [
      paragraph("opening"),
      table([
        row([cell([paragraph("outer visible"), visibleNested])]),
        row([cell([paragraph("hidden"), hiddenNested])], true),
        row([cell([paragraph("outer trailing")])]),
      ]),
      table([row([cell([paragraph("body trailing")])])]),
    ]);

    const direct = folioStoryTables(doc);
    const projected = storyTablesOf(createFolioAIEditSnapshot(doc));

    expect(projected.map(({ index, start }) => ({ index, start }))).toEqual(
      direct.map(({ index, start }) => ({ index, start })),
    );
    expect(projected).toHaveLength(3);
    for (const [index, tableProjection] of projected.entries()) {
      expect(tableProjection.node).toBe(direct.at(index)?.node);
    }
  });

  test("binds each table census to the immutable document that produced its snapshot", () => {
    const before = schema.node("doc", null, [
      table([row([cell([paragraph("before mutation")])])]),
    ]);
    const after = schema.node("doc", null, [
      table([row([cell([paragraph("after mutation")])])]),
      table([row([cell([paragraph("new table")])])]),
    ]);

    const beforeSnapshot = createFolioAIEditSnapshot(before);
    const afterSnapshot = createFolioAIEditSnapshot(after);

    expect(
      storyTablesOf(beforeSnapshot).map(({ node }) => node.textContent),
    ).toEqual(["before mutation"]);
    expect(
      storyTablesOf(afterSnapshot).map(({ node }) => node.textContent),
    ).toEqual(["after mutation", "new table"]);
  });

  test("projects carrierless run marks without consulting the style package", () => {
    const refuseStyleResolution = (): never => {
      throw new Error(
        "Carrierless run marks already own their effective formatting",
      );
    };
    const styleResolver = {
      getDefaultCharacterStyle: refuseStyleResolution,
      getDefaultParagraphStyle: refuseStyleResolution,
      getDocDefaults: refuseStyleResolution,
      getRunStyleOwnProperties: refuseStyleResolution,
      getStyle: refuseStyleResolution,
      resolveParagraphStyle: refuseStyleResolution,
    } satisfies RunStyleResolver;
    const inheritedMarks = [
      folioSchema.mark("bold"),
      folioSchema.mark("fontSize", { size: 22 }),
    ];
    const doc = folioSchema.node("doc", null, [
      folioSchema.node(
        "paragraph",
        {
          paraId: "A1000001",
          defaultTextFormatting: { bold: true, fontSize: 22 },
        },
        [
          folioSchema.text("Inherited", inheritedMarks),
          folioSchema.text(" direct", [
            ...inheritedMarks,
            folioSchema.mark("italic"),
          ]),
        ],
      ),
    ]);

    expect(
      createFolioAIEditSnapshotWithStyleResolver(doc, styleResolver).blocks.at(
        0,
      )?.previewRuns,
    ).toEqual([
      { text: "Inherited", bold: true, fontSizePt: 11 },
      {
        text: " direct",
        bold: true,
        italic: true,
        fontSizePt: 11,
        directFormatting: { italic: true },
      },
    ]);
  });

  test("rebinds imported paragraph styles to the proven candidate resolver", () => {
    const source = createFolioAIEditSnapshotWithStyleResolver(
      folioSchema.node("doc", null, [
        folioSchema.node(
          "paragraph",
          { paraId: "A1000001", styleId: "SourceStyle" },
          [folioSchema.text("Styled")],
        ),
      ]),
      createStyleResolver({
        styles: [
          { styleId: "SourceStyle", type: "paragraph", rPr: { bold: true } },
        ],
      }),
    );
    const candidateResolver = createStyleResolver({
      styles: [
        {
          styleId: "FolioImportedStyle1",
          type: "paragraph",
          rPr: { bold: true },
        },
      ],
    });

    const remapped = remapFolioAIEditSnapshotStyleReferences({
      snapshot: source,
      styleIdMap: new Map([["SourceStyle", "FolioImportedStyle1"]]),
      defaultParagraphStyleId: undefined,
      importedStyleResolver: candidateResolver,
    });

    expect(sourceDocumentOf(remapped).firstChild?.attrs["styleId"]).toBe(
      "FolioImportedStyle1",
    );
    expect(styleResolverOf(remapped)).toBe(candidateResolver);
  });

  test("projects styled hidden text out of both block text and preview runs", () => {
    const bold = folioSchema.mark("bold");
    const hidden = folioSchema.mark("hidden");
    const doc = folioSchema.node("doc", null, [
      folioSchema.node("paragraph", null, [
        folioSchema.text("Shown ", [bold]),
        folioSchema.text("secret", [bold, hidden]),
      ]),
    ]);

    const snapshot = createFolioAIEditSnapshot(doc);
    const block = snapshot.blocks.at(0);

    expect(block?.text).toBe("Shown ");
    expect(block?.previewRuns).toEqual([
      { text: "Shown ", bold: true, directFormatting: { bold: true } },
    ]);
    expect(block?.previewRuns?.map(({ text }) => text).join("")).toBe(
      block?.text,
    );
    expect(compareContent({ base: snapshot, revised: snapshot }).isOk()).toBe(
      true,
    );
  });

  test("keeps preview text on the same clean projection as field results", () => {
    const bold = folioSchema.mark("bold");
    const field = folioSchema.node(
      "field",
      {
        fieldType: "NUMPAGES",
        instruction: " NUMPAGES ",
        displayText: "3",
        fieldKind: "simple",
      },
      undefined,
      [bold],
    );
    const structured = folioSchema.node(
      "structuredField",
      {
        fieldType: "REF",
        instruction: " REF target ",
        displayText: "shown",
      },
      [folioSchema.text("shown", [bold])],
    );
    const doc = folioSchema.node("doc", null, [
      folioSchema.node("paragraph", null, [
        folioSchema.text("Label ", [bold]),
        field,
      ]),
      folioSchema.node("paragraph", null, [structured]),
    ]);

    const blocks = createFolioAIEditSnapshot(doc).blocks;
    for (const block of blocks) {
      expect(block.previewRuns?.map(({ text }) => text).join("") ?? "").toBe(
        block.text,
      );
    }
    expect(blocks[0]?.text).toBe("Label 3");
    expect(blocks[1]?.text).toBe("shown");
  });

  test("includes inline control characters in preview text", () => {
    const doc = folioSchema.node("doc", null, [
      folioSchema.node("paragraph", null, [
        folioSchema.text("Before", [folioSchema.mark("bold")]),
        folioSchema.node("hardBreak"),
        folioSchema.text("After"),
      ]),
    ]);

    const block = createFolioAIEditSnapshot(doc).blocks.at(0);
    expect(block?.text).toBe("Before\nAfter");
    expect(block?.previewRuns?.map(({ text }) => text).join("")).toBe(
      block?.text,
    );
  });

  test("retains authored boolean-off runs when their effective formatting is unchanged", () => {
    const properties = ["bold", "italic", "underline", "strike"] as const;
    for (const property of properties) {
      const authoredOff =
        property === "underline"
          ? folioSchema.mark("runFormattingOverride", {
              underline: "none",
              _authoredValues: { underline: { style: "none" } },
            })
          : folioSchema.mark("runFormattingOverride", {
              [property]: false,
              _authoredOff: [property],
            });
      const direct = folioSchema.node("doc", null, [
        folioSchema.node("paragraph", null, [
          folioSchema.text("off", [authoredOff]),
        ]),
      ]);
      const absent = folioSchema.node("doc", null, [
        folioSchema.node("paragraph", null, [folioSchema.text("off")]),
      ]);

      expect(
        createFolioAIEditSnapshot(direct).blocks.at(0)?.previewRuns,
      ).toEqual([{ text: "off", directFormatting: { [property]: false } }]);
      expect(
        createFolioAIEditSnapshot(absent).blocks.at(0)?.previewRuns,
      ).toBeUndefined();
    }
  });

  test("keeps authored-only run partitions distinct from unformatted text", () => {
    const boldOff = folioSchema.mark("runFormattingOverride", {
      bold: false,
      _authoredOff: ["bold"],
    });
    const italicOff = folioSchema.mark("runFormattingOverride", {
      italic: false,
      _authoredOff: ["italic"],
    });
    const doc = folioSchema.node("doc", null, [
      folioSchema.node("paragraph", null, [
        folioSchema.text("A", [boldOff]),
        folioSchema.text("B"),
        folioSchema.text("C", [italicOff]),
      ]),
    ]);

    expect(createFolioAIEditSnapshot(doc).blocks.at(0)?.previewRuns).toEqual([
      { text: "A", directFormatting: { bold: false } },
      { text: "B" },
      { text: "C", directFormatting: { italic: false } },
    ]);
  });

  test("the seq- ids are the same whether or not blank paragraphs are there", () => {
    // The published contract: `seq-NNNN` counts the paragraphs that carry
    // text. A host extractor derives the same numbers, and a stored citation
    // has to keep naming its paragraph, so blank paragraphs may never take a
    // position in that sequence however many of them a document grows.
    const contentTexts = ["first", "second", "third", "fourth"];
    const withoutBlanks = schema.node(
      "doc",
      null,
      contentTexts.map((text) => paragraph(text)),
    );
    const withBlanks = schema.node("doc", null, [
      paragraph(""),
      paragraph("first"),
      paragraph(""),
      paragraph(""),
      paragraph("second"),
      paragraph("third"),
      paragraph(""),
      paragraph("fourth"),
      paragraph(""),
    ]);

    const seqIdsOf = (doc: PMNode): string[] =>
      createFolioAIEditSnapshot(doc)
        .blocks.filter(isFolioAIContentBlock)
        .map(({ id }) => id);

    expect(seqIdsOf(withoutBlanks)).toEqual([
      "seq-0001",
      "seq-0002",
      "seq-0003",
      "seq-0004",
    ]);
    expect(seqIdsOf(withBlanks)).toEqual(seqIdsOf(withoutBlanks));

    // The blanks are addressable, and in their own sequence.
    expect(
      createFolioAIEditSnapshot(withBlanks)
        .blocks.filter((block) => !isFolioAIContentBlock(block))
        .map(({ id }) => id),
    ).toEqual([
      "blank-0001",
      "blank-0002",
      "blank-0003",
      "blank-0004",
      "blank-0005",
    ]);
  });

  test("a seq- id resolves to the paragraph it numbered, past any blanks", () => {
    const doc = schema.node("doc", null, [
      paragraph(""),
      paragraph("first"),
      paragraph(""),
      paragraph("second"),
    ]);
    const snapshot = createFolioAIEditSnapshot(doc);

    expect(resolveSequentialBlockAnchor("seq-0002", snapshot)?.text).toBe(
      "second",
    );
    expect(resolveSequentialBlockAnchor("seq-0003", snapshot)).toBeUndefined();
  });

  test("classifies a numbered heading as a heading that shows its number", () => {
    const heading2 = { kind: "heading", level: 1 };
    const numbered = paragraphNumberingFromSlots({ numId: 5, ilvl: 0 });
    const numberedParagraph = (attrs: Record<string, unknown>, text: string) =>
      folioSchema.node("paragraph", attrs, [folioSchema.text(text)]);
    const doc = folioSchema.node("doc", null, [
      numberedParagraph(
        { outlineLevel: heading2, numPr: numbered, listMarker: "1." },
        "Numbered",
      ),
      numberedParagraph(
        {
          outlineLevel: heading2,
          numPr: numbered,
          listMarker: "Art. 2",
          listMarkerHidden: true,
        },
        "Hidden marker heading",
      ),
      numberedParagraph(
        { numPr: numbered, listMarker: "3.", listMarkerHidden: true },
        "Hidden marker",
      ),
      numberedParagraph(
        { numPr: paragraphNumberingFromSlots({ numId: 0 }) },
        "Cancelled",
      ),
      numberedParagraph({ numPr: numbered, listMarker: "4." }, "Item"),
      numberedParagraph(
        { numPr: numbered, listMarkerTemplate: "" },
        "Empty marker item",
      ),
    ]);

    const blocks = createFolioAIEditSnapshot(doc)
      .blocks.map(expectParagraphBlock)
      .map(
        ({
          text,
          kind,
          headingLevel,
          displayLabel,
          listReference,
          statedNumbering,
        }) => ({
          text,
          kind,
          headingLevel,
          displayLabel,
          listReference: listReference ?? null,
          statedNumbering,
        }),
      );

    expect(blocks).toEqual([
      {
        text: "Numbered",
        kind: "heading",
        headingLevel: 2,
        displayLabel: "1.",
        listReference: { numId: 5, level: 0 },
        statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
      },
      {
        text: "Hidden marker heading",
        kind: "heading",
        headingLevel: 2,
        displayLabel: undefined,
        listReference: null,
        statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
      },
      {
        text: "Hidden marker",
        kind: "paragraph",
        headingLevel: undefined,
        displayLabel: undefined,
        listReference: null,
        statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
      },
      {
        text: "Cancelled",
        kind: "paragraph",
        headingLevel: undefined,
        displayLabel: undefined,
        listReference: null,
        statedNumbering: { kind: "none" },
      },
      {
        text: "Item",
        kind: "listItem",
        headingLevel: undefined,
        displayLabel: "4.",
        listReference: { numId: 5, level: 0 },
        statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
      },
      {
        text: "Empty marker item",
        kind: "listItem",
        headingLevel: undefined,
        displayLabel: "",
        listReference: { numId: 5, level: 0 },
        statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
      },
    ]);
  });

  test("honors a hidden projected list marker when called with a document", () => {
    const numbered = paragraphNumberingFromSlots({ numId: 5, ilvl: 0 });
    const doc = folioSchema.node("doc", null, [
      folioSchema.node(
        "paragraph",
        { numPr: numbered, listMarker: "1.", listMarkerHidden: true },
        [folioSchema.text("Hidden marker")],
      ),
    ]);

    const block = expectParagraphBlock(
      createFolioAIEditSnapshot(doc).blocks.at(0),
    );
    expect(block).toMatchObject({
      kind: "paragraph",
      statedNumbering: paragraphNumberingReference({ numId: 5, ilvl: 0 }),
    });
    expect(block).not.toHaveProperty("listReference");
    expect(block).not.toHaveProperty("displayLabel");
  });

  test("rebinds styled numbering without cancelling the original review marker", () => {
    const authored = paragraphNumberingFromSlots({ numId: 5, ilvl: 0 });
    const cancelled = paragraphNumberingFromSlots({ numId: 0 });
    const change = {
      type: "paragraphPropertyChange",
      info: { id: 1, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
      previousFormatting: { numPr: authored, listMarker: "1." },
    };
    const cases = [
      { text: "Existing", attrs: {}, reference: { numId: 5, level: 0 } },
      {
        text: "Stale inherited marker",
        attrs: { numPrFromStyle: authored, listMarker: "9." },
        reference: { numId: 5, level: 0 },
      },
      {
        text: "Pending insertion",
        attrs: { pPrMark: { kind: "ins", id: 2, author: "Reviewer" } },
        reference: null,
      },
      { text: "Cancelled", attrs: { numPr: cancelled }, reference: null },
      {
        text: "Standalone projection",
        attrs: {
          listMarker: "7.",
          _propertyChanges: [
            { ...change, previousFormatting: { styleId: "Heading1" } },
          ],
        },
        reference: null,
      },
    ];
    const doc = folioSchema.node(
      "doc",
      null,
      cases.map(({ text, attrs }) =>
        folioSchema.node(
          "paragraph",
          Object.assign(
            { styleId: "Heading1", _propertyChanges: [change] },
            attrs,
          ),
          folioSchema.text(text),
        ),
      ),
    );
    const resolver = createStyleResolver({
      styles: [{ styleId: "Heading1", type: "paragraph" }],
    });
    const blocks = createFolioAIEditSnapshotWithStyleResolver(
      doc,
      resolver,
    ).blocks.map(expectParagraphBlock);
    expect(blocks.map(({ listReference }) => listReference ?? null)).toEqual(
      cases.map(({ reference }) => reference),
    );
    expect(blocks.at(-1)?.displayLabel).toBe("7.");
  });

  test("uses the pending paragraph-property level when it hides a marker", () => {
    const visible = paragraphNumberingFromSlots({ numId: 5, ilvl: 0 });
    const hidden = paragraphNumberingFromSlots({ numId: 5, ilvl: 1 });
    const doc = folioSchema.node("doc", null, [
      folioSchema.node(
        "paragraph",
        {
          numPr: hidden,
          listMarker: "a.",
          listMarkerHidden: true,
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 1, author: "Reviewer", date: "2026-01-01T00:00:00Z" },
              previousFormatting: { numPr: visible, listMarker: "1." },
            },
          ],
        },
        [folioSchema.text("Hidden pending level")],
      ),
    ]);

    const block = expectParagraphBlock(
      createFolioAIEditSnapshot(doc).blocks.at(0),
    );
    expect(block.kind).toBe("paragraph");
    expect(block.statedNumbering).toEqual(
      paragraphNumberingReference({ numId: 5, ilvl: 1 }),
    );
    expect(block).not.toHaveProperty("listReference");
    expect(block).not.toHaveProperty("displayLabel");
  });
});

test("opaque diagnostic blocks expose no paragraph numbering", () => {
  const doc = folioSchema.node("doc", null, [
    folioSchema.node(
      "paragraph",
      { paraId: "12345678" },
      folioSchema.text("Plain"),
    ),
    folioSchema.node("preservedBlock", {
      xml: '<w:altChunk xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>',
    }),
  ]);
  const blocks = createFolioAIEditSnapshot(doc).blocks;
  const diagnostic = blocks.find((block) => block.kind === "diagnostic");
  expect(diagnostic).toBeDefined();
  expect(diagnostic).not.toHaveProperty("statedNumbering");
  expect(diagnostic).not.toHaveProperty("listReference");
  const plainBlock = expectParagraphBlock(
    blocks.find((block) => block.kind === "paragraph"),
  );
  expect(plainBlock.statedNumbering).toEqual({ kind: "inherit" });
});
