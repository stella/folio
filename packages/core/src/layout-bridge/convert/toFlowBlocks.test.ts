import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import { EditorState, TextSelection } from "prosemirror-state";

import {
  expectParagraphBlock,
  expectParagraphFlowBlock,
} from "../../../../../test/paragraphBlock";
import {
  requireMarkType,
  requireNodeType,
} from "../../../../../test/schemaTypes";
import { createFolioAIEditSnapshot } from "../../ai-edits/snapshot";
import { hashParagraphBlock } from "../../layout-engine/measure/cache";
import { getHyperlinkInstanceIndex } from "../../layout-engine/measure/hyperlinkInstance";
import {
  buildFontString,
  buildRunFontStyle,
} from "../../layout-engine/measure/measureHelpers";
import { getTextBoxGroupId } from "../../layout-engine/textBoxGroup";
import { insertPageBreak } from "../../prosemirror/commands/pageBreak";
import { toProseDoc } from "../../prosemirror/conversion/toProseDoc";
import { schema } from "../../prosemirror/schema";
import type {
  Document,
  Hyperlink,
  Paragraph,
  ParagraphAlignment,
  TabStopAlignment,
} from "../../types/document";
import {
  PARAGRAPH_ALIGNMENT_VALUES,
  TAB_STOP_ALIGNMENT_VALUES,
} from "../../types/documentEnumValues";
import { AUTO_PARAGRAPH_SPACING_PX } from "../../utils/units";
import { HYPERLINK_ATTRIBUTE_CHANGES } from "./__fixtures__/hyperlinkAttributeChanges";
import { ParagraphBlockCache } from "./paragraphBlockCache";
import { toFlowBlocks } from "./toFlowBlocks";

describe("toFlowBlocks paragraph formatting", () => {
  type FlowAlignment = "left" | "center" | "right" | "justify";

  /** What each `ST_Jc` member paints as in a left-to-right paragraph. */
  const expectedFlowAlignment = {
    start: "left",
    end: "right",
    numTab: "left",
    left: "left",
    center: "center",
    right: "right",
    both: "justify",
    distribute: "justify",
    mediumKashida: "justify",
    highKashida: "justify",
    lowKashida: "justify",
    thaiDistribute: "justify",
  } as const satisfies Record<ParagraphAlignment, FlowAlignment>;

  /**
   * And in a right-to-left one. Only the direction-aware members move: this is
   * what makes `start` a member rather than a spelling of `left`.
   */
  const expectedRightToLeftFlowAlignment = {
    ...expectedFlowAlignment,
    start: "right",
    end: "left",
    numTab: "right",
  } as const satisfies Record<ParagraphAlignment, FlowAlignment>;

  const RIGHT_TO_LEFT = { source: "manual", value: "rtl" } as const;

  const alignedParagraph = (
    alignment: ParagraphAlignment,
    rightToLeft = false,
  ) =>
    toFlowBlocks(
      schema.node("doc", null, [
        schema.node(
          "paragraph",
          { alignment, ...(rightToLeft ? { direction: RIGHT_TO_LEFT } : {}) },
          [schema.text("Aligned paragraph")],
        ),
      ]),
    ).at(0);

  test.each(PARAGRAPH_ALIGNMENT_VALUES)(
    "projects %s alignment to the layout engine",
    (alignment) => {
      const paragraph = alignedParagraph(alignment);

      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind !== "paragraph") {
        return;
      }
      expect(paragraph.attrs?.alignment).toBe(expectedFlowAlignment[alignment]);
    },
  );

  test.each(PARAGRAPH_ALIGNMENT_VALUES)(
    "projects %s alignment in a right-to-left paragraph",
    (alignment) => {
      const paragraph = alignedParagraph(alignment, true);

      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind !== "paragraph") {
        return;
      }
      expect(paragraph.attrs?.alignment).toBe(
        expectedRightToLeftFlowAlignment[alignment],
      );
    },
  );

  /** `ST_TabJc` to the layout engine's tab alignment, left-to-right. */
  const expectedTabAlignment = {
    start: "start",
    end: "end",
    num: "start",
    left: "start",
    right: "end",
    center: "center",
    decimal: "decimal",
    bar: "bar",
    clear: "clear",
  } as const satisfies Record<TabStopAlignment, string>;

  const tabbedParagraph = (alignment: TabStopAlignment, rightToLeft = false) =>
    toFlowBlocks(
      schema.node("doc", null, [
        schema.node(
          "paragraph",
          {
            tabs: [{ position: 720, alignment }],
            ...(rightToLeft ? { direction: RIGHT_TO_LEFT } : {}),
          },
          [schema.text("Tabbed paragraph")],
        ),
      ]),
    ).at(0);

  test.each(TAB_STOP_ALIGNMENT_VALUES)(
    "projects a %s tab stop to the layout engine",
    (alignment) => {
      const paragraph = tabbedParagraph(alignment);

      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind !== "paragraph") {
        return;
      }
      expect(paragraph.attrs?.tabs?.at(0)?.val).toBe(
        expectedTabAlignment[alignment],
      );
    },
  );

  // The engine's `start`/`end` name the line's left and right edges, so only
  // `ST_TabJc`'s own direction-aware members move with the paragraph.
  test("a right-to-left paragraph flips a logical tab stop and nothing else", () => {
    expect(tabbedParagraph("start", true)).toMatchObject({
      attrs: { tabs: [{ val: "end" }] },
    });
    expect(tabbedParagraph("end", true)).toMatchObject({
      attrs: { tabs: [{ val: "start" }] },
    });
    expect(tabbedParagraph("left", true)).toMatchObject({
      attrs: { tabs: [{ val: "start" }] },
    });
    expect(tabbedParagraph("right", true)).toMatchObject({
      attrs: { tabs: [{ val: "end" }] },
    });
  });

  test("keeps deleted runs on their original formatting hierarchy", () => {
    const deletion = schema.mark("deletion", {
      revisionId: 1,
      author: "Reviewer",
      _historicalFormatting: true,
    });
    const oldFont = schema.mark("fontFamily", {
      ascii: "Times New Roman",
      hAnsi: "Times New Roman",
    });
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: {
            fontFamily: { ascii: "Aptos", hAnsi: "Aptos" },
            fontSize: 22,
          },
        },
        [schema.text("Deleted", [oldFont, deletion]), schema.text("Current")],
      ),
    ]);
    const paragraph = toFlowBlocks(doc, { defaultSize: 10 }).at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      return;
    }
    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "text",
      text: "Deleted",
      fontFamily: "Times New Roman",
      fontSize: 10,
      isDeletion: true,
    });
    expect(paragraph.runs.at(1)).toMatchObject({
      kind: "text",
      text: "Current",
      fontFamily: "Aptos",
      fontSize: 11,
    });
  });

  test("keeps newly tracked deletions on the current paragraph formatting", () => {
    const deletion = schema.mark("deletion", {
      revisionId: 1,
      author: "Reviewer",
    });
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: {
            fontFamily: { ascii: "Aptos", hAnsi: "Aptos" },
            fontSize: 22,
          },
        },
        [schema.text("Deleted", [deletion])],
      ),
    ]);
    const paragraph = toFlowBlocks(doc, { defaultSize: 10 }).at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") return;
    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "text",
      text: "Deleted",
      fontFamily: "Aptos",
      fontSize: 11,
      isDeletion: true,
    });
  });

  test("moves each section-owned start mode to its preceding boundary", () => {
    const doc = schema.node("doc", { _finalSectionStart: "evenPage" }, [
      schema.node("paragraph", {
        _sectionProperties: { sectionStart: "continuous" },
      }),
      schema.node("paragraph", {
        _sectionProperties: { sectionStart: "oddPage" },
      }),
      schema.node("paragraph"),
    ]);

    const breaks = toFlowBlocks(doc).filter(
      (block) => block.kind === "sectionBreak",
    );

    expect(breaks.map((block) => block.type)).toEqual(["oddPage", "evenPage"]);
  });

  test("keeps an omitted following section start omitted", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        _sectionProperties: { sectionStart: "continuous" },
      }),
      schema.node("paragraph", { _sectionProperties: {} }),
      schema.node("paragraph"),
    ]);

    const breaks = toFlowBlocks(doc).filter(
      (block) => block.kind === "sectionBreak",
    );

    expect(breaks.map((block) => block.type)).toEqual([undefined, undefined]);
  });

  test("projects authored section page-number restarts", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        _sectionProperties: {
          pageNumbering: { start: 13, format: "lowerRoman" },
        },
      }),
    ]);

    expect(
      toFlowBlocks(doc, {}).find((block) => block.kind === "sectionBreak"),
    ).toMatchObject({
      kind: "sectionBreak",
      pageNumbering: { type: "restart", start: 13, format: "lowerRoman" },
    });
  });

  test("stamps each top-level paragraph with its section line pitch", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { _sectionProperties: { docGrid: { type: "lines", linePitch: 360 } } },
        [schema.text("First section")],
      ),
      schema.node("paragraph", null, [schema.text("Final section")]),
    ]);

    const blocks = toFlowBlocks(doc, {
      finalSectionDocumentGridLinePitchTwips: 480,
    });
    const paragraphs = blocks.filter((block) => block.kind === "paragraph");

    expect(paragraphs.at(0)?.attrs?.documentGridLinePitch).toBe(24);
    expect(paragraphs.at(1)?.attrs?.documentGridLinePitch).toBe(32);
  });

  test("does not apply the body line grid to table-cell paragraphs", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Cell")]),
        ]),
      ]),
    ]);
    const blocks = toFlowBlocks(schema.node("doc", null, [table]), {
      finalSectionDocumentGridLinePitchTwips: 360,
    });
    const tableBlock = blocks.at(0);

    expect(tableBlock?.kind).toBe("table");
    if (tableBlock?.kind !== "table") {
      return;
    }
    const cellParagraph = tableBlock.rows.at(0)?.cells.at(0)?.blocks.at(0);
    expect(cellParagraph?.kind).toBe("paragraph");
    if (cellParagraph?.kind !== "paragraph") {
      return;
    }
    expect(cellParagraph.attrs?.documentGridLinePitch).toBeUndefined();
  });

  test("applies the section line grid to nested table cells when requested", () => {
    const nestedTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Nested")]),
        ]),
      ]),
    ]);
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Cell")]),
          nestedTable,
        ]),
      ]),
    ]);
    const blocks = toFlowBlocks(
      schema.node("doc", { _adjustLineHeightInTable: true }, [table]),
      {
        finalSectionDocumentGridLinePitchTwips: 360,
      },
    );
    const tableBlock = blocks.at(0);

    expect(tableBlock?.kind).toBe("table");
    if (tableBlock?.kind !== "table") {
      return;
    }
    const cellBlocks = tableBlock.rows.at(0)?.cells.at(0)?.blocks;
    const cellParagraph = cellBlocks?.at(0);
    const nestedTableBlock = cellBlocks?.at(1);
    expect(cellParagraph?.kind).toBe("paragraph");
    expect(nestedTableBlock?.kind).toBe("table");
    if (
      cellParagraph?.kind !== "paragraph" ||
      nestedTableBlock?.kind !== "table"
    ) {
      return;
    }
    expect(cellParagraph.attrs?.documentGridLinePitch).toBe(24);
    const nestedParagraph = nestedTableBlock.rows
      .at(0)
      ?.cells.at(0)
      ?.blocks.at(0);
    expect(nestedParagraph?.kind).toBe("paragraph");
    if (nestedParagraph?.kind === "paragraph") {
      expect(nestedParagraph.attrs?.documentGridLinePitch).toBe(24);
    }
  });

  test("lays out a trailing page-break section mark on the following page", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _sectionProperties: { sectionStart: "continuous" },
          spaceBefore: 300,
          spaceAfter: 40,
          lineSpacing: 1_000,
          lineSpacingRule: "exact",
          _trailingPageBreak: true,
          paraId: "A1B2C3D4",
          bookmarks: [{ id: 7, name: "section-cover" }],
          borders: {
            bottom: { style: "single", size: 8, color: { rgb: "000000" } },
          },
          shading: { fill: { rgb: "FFFF00" } },
          pageBreakBefore: true,
          renderedPageBreakBefore: true,
        },
        [schema.text("Section cover")],
      ),
      schema.node("pageBreak"),
      schema.node("paragraph", null, [schema.text("Next page")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
    const carrier = blocks.at(2);
    expect(carrier?.kind).toBe("paragraph");
    if (carrier?.kind !== "paragraph") {
      return;
    }
    expect(carrier.runs).toEqual([]);
    expect(carrier.paraId).toBeUndefined();
    expect(carrier.bookmarks).toBeUndefined();
    expect(carrier.attrs?.spacing?.after).toBeCloseTo(40 / 15);
    expect(carrier.attrs?.spacing?.line).toBeCloseTo(1_000 / 15);
    expect(carrier.attrs?.spacing?.before).toBeUndefined();
    expect(carrier.attrs?.borders).toBeUndefined();
    expect(carrier.attrs?.shading).toBeUndefined();
    expect(carrier.attrs?.pageBreakBefore).toBeUndefined();
    expect(carrier.attrs?.renderedPageBreakBefore).toBeUndefined();
  });

  test("does not retain an imported trailing break after the break node is removed", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _sectionProperties: { sectionStart: "continuous" },
          _trailingPageBreak: true,
        },
        [schema.text("Section cover")],
      ),
      schema.node("paragraph", null, [schema.text("Next paragraph")]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test("coalesces a trailing page break into an incoming continuous section", () => {
    const doc = schema.node("doc", { _finalSectionStart: "continuous" }, [
      schema.node(
        "paragraph",
        {
          _sectionProperties: {},
          _trailingPageBreak: true,
        },
        [schema.text("Synthetic section ending")],
      ),
      schema.node("pageBreak"),
      schema.node("paragraph", null, [schema.text("Synthetic continuation")]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test("keeps the trailing page break when its paragraph mark moves", () => {
    const doc = schema.node("doc", { _finalSectionStart: "continuous" }, [
      schema.node(
        "paragraph",
        {
          _sectionProperties: {},
          _trailingPageBreak: true,
        },
        [schema.text("Synthetic section ending")],
      ),
      schema.node("pageBreak"),
      schema.node("paragraph", null, [schema.text("Synthetic continuation")]),
    ]);

    expect(
      toFlowBlocks(doc, { splitPageBreakAndParagraphMark: true }).map(
        (block) => block.kind,
      ),
    ).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test.each([
    {
      name: "break-only",
      content: [schema.node("pageBreakRun")],
      compact: ["sectionBreak", "paragraph"],
      split: ["pageBreak", "paragraph", "sectionBreak", "paragraph"],
    },
    {
      name: "text plus trailing break",
      content: [schema.text("Section ending"), schema.node("pageBreakRun")],
      compact: ["paragraph", "sectionBreak", "paragraph"],
      split: [
        "paragraph",
        "pageBreak",
        "paragraph",
        "sectionBreak",
        "paragraph",
      ],
    },
  ])(
    "coalesces an inline $name before a continuous section only in compact paragraph-mark mode",
    ({ content, compact, split }) => {
      const doc = schema.node("doc", { _finalSectionStart: "continuous" }, [
        schema.node("paragraph", { _sectionProperties: {} }, content),
        schema.node("paragraph", null, [schema.text("Following section")]),
      ]);

      expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual(compact);
      expect(
        toFlowBlocks(doc, { splitPageBreakAndParagraphMark: true }).map(
          (block) => block.kind,
        ),
      ).toEqual(split);
    },
  );

  test("keeps an inserted trailing page-break boundary before a continuous section", () => {
    const insertion = schema.mark("insertion", {
      author: "Reviewer",
      revisionId: 17,
    });
    const doc = schema.node("doc", { _finalSectionStart: "continuous" }, [
      schema.node("paragraph", { _sectionProperties: {} }, [
        schema.text("Section ending"),
        schema.node("pageBreakRun", null, null, [insertion]),
      ]),
      schema.node("paragraph", null, [schema.text("Following section")]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test.each([
    {
      name: "leading",
      content: [schema.node("pageBreakRun"), schema.text("A")],
      kinds: ["pageBreak", "paragraph"],
      text: ["A"],
    },
    {
      name: "trailing",
      content: [schema.text("A"), schema.node("pageBreakRun")],
      kinds: ["paragraph", "pageBreak"],
      text: ["A"],
    },
    {
      name: "interior",
      content: [
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
      ],
      kinds: ["paragraph", "pageBreak", "paragraph"],
      text: ["A", "B"],
    },
    {
      name: "multiple",
      content: [
        schema.node("pageBreakRun"),
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
        schema.node("pageBreakRun"),
      ],
      kinds: ["pageBreak", "paragraph", "pageBreak", "paragraph", "pageBreak"],
      text: ["A", "B"],
    },
  ])(
    "projects every $name inline page break at its exact boundary",
    ({ content, kinds, text }) => {
      const blocks = toFlowBlocks(
        schema.node("doc", null, [schema.node("paragraph", null, content)]),
      );

      expect(blocks.map((block) => block.kind)).toEqual(kinds);
      expect(
        blocks.flatMap((block) =>
          block.kind === "paragraph"
            ? block.runs.flatMap((run) =>
                run.kind === "text" ? [run.text] : [],
              )
            : [],
        ),
      ).toEqual(text);
    },
  );

  test("maps a trailing paragraph mark after its page break in split mode", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("A"),
        schema.node("pageBreakRun"),
      ]),
    ]);

    const blocks = toFlowBlocks(doc, { splitPageBreakAndParagraphMark: true });

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
    ]);
    expect(blocks.at(1)).toMatchObject({ pmStart: 2, pmEnd: 3 });
    expect(blocks.at(2)).toMatchObject({ pmStart: 3, pmEnd: 4 });
    expect(
      expectParagraphFlowBlock(blocks.at(2)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeFalsy();
  });

  test.each([
    {
      name: "first-line",
      paragraphAttrs: { indentLeft: 720, indentFirstLine: 360 },
      firstIndent: { left: 48, firstLine: 24 },
    },
    {
      name: "hanging",
      paragraphAttrs: {
        indentLeft: 720,
        indentFirstLine: -360,
        hangingIndent: true,
      },
      firstIndent: { left: 48, hanging: 24 },
    },
  ])(
    "does not restart $name indentation after an interior page break",
    (shape) => {
      const doc = schema.node("doc", null, [
        schema.node(
          "paragraph",
          {
            ...shape.paragraphAttrs,
            pageBreakBefore: true,
            renderedPageBreakBefore: true,
          },
          [schema.text("A"), schema.node("pageBreakRun"), schema.text("B")],
        ),
      ]);

      const paragraphs = toFlowBlocks(doc).filter(
        (block) => block.kind === "paragraph",
      );

      expect(paragraphs.at(0)?.attrs?.indent).toEqual(shape.firstIndent);
      expect(paragraphs.at(1)?.attrs?.indent).toEqual({ left: 48 });
      expect(paragraphs.at(0)?.attrs?.pageBreakBefore).toBe(true);
      expect(paragraphs.at(1)?.attrs?.pageBreakBefore).toBeUndefined();
      expect(paragraphs.at(1)?.attrs?.renderedPageBreakBefore).toBeUndefined();
    },
  );

  test("keeps paragraph-end and paragraph-start ownership on the correct fragments", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          bookmarks: [{ id: 7, name: "owned-start" }],
          defaultTextFormatting: { fontSize: 24, fontSizeCs: 36, rtl: true },
          keepNext: true,
          listMarker: "1.",
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          runInWithNext: true,
        },
        [schema.text("A"), schema.node("pageBreakRun"), schema.text("B")],
      ),
    ]);

    const paragraphs = toFlowBlocks(doc).filter(
      (block) => block.kind === "paragraph",
    );

    expect(paragraphs.at(0)?.bookmarks).toEqual(["owned-start"]);
    expect(paragraphs.at(1)?.bookmarks).toBeUndefined();
    expect(paragraphs.at(0)?.attrs?.keepNext).toBeUndefined();
    expect(paragraphs.at(0)?.attrs?.runInWithNext).toBeUndefined();
    expect(paragraphs.at(0)?.attrs?.listParagraphMarkFontSize).toBeUndefined();
    expect(paragraphs.at(1)?.attrs).toMatchObject({
      keepNext: true,
      runInWithNext: true,
      listParagraphMarkFontSize: 18,
    });
  });

  // A paragraph property describing the paragraph as a whole applies to each
  // fragment the split produces. That is an approximation; refusing it stopped
  // the document from being laid out or exported at all.
  test.each([
    {
      name: "frame",
      attrs: { _originalFormatting: { frame: { width: 720 } } },
    },
    { name: "outline", attrs: { outlineLevel: { kind: "heading", level: 0 } } },
    {
      name: "borders",
      attrs: { borders: { bottom: { style: "single", size: 8 } } },
    },
  ])("splits a paragraph whose $name the split cannot own exactly", (shape) => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", shape.attrs, [
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
      ]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
    ]);
  });

  // Splitting a paragraph at its breaks keeps the paragraph's block id on the
  // first fragment, which is the id an anchor resolves its host through.
  test("splits a paragraph whose text-box anchor precedes its page-break run", () => {
    const anchor = schema.node("textBoxAnchor", { anchorId: "paragraph:0" });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("A"),
        anchor,
        schema.node("pageBreakRun"),
        schema.text("B"),
      ]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
    ]);
  });

  test("splits a paragraph whose text-box anchor follows a page-break run", () => {
    const anchor = schema.node("textBoxAnchor", { anchorId: "paragraph:0" });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("A"),
        schema.node("pageBreakRun"),
        anchor,
        schema.text("B"),
      ]),
    ]);

    expect(toFlowBlocks(doc).map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
    ]);
  });

  test.each([
    {
      name: "insertion",
      markName: "insertion",
      moveKind: null,
      paginates: true,
    },
    {
      name: "moveTo",
      markName: "insertion",
      moveKind: "moveTo",
      paginates: true,
    },
    {
      name: "deletion",
      markName: "deletion",
      moveKind: null,
      paginates: false,
    },
    {
      name: "moveFrom",
      markName: "deletion",
      moveKind: "moveFrom",
      paginates: false,
    },
  ] as const)(
    "projects a $name page-break revision in review view",
    (shape) => {
      const change = schema.mark(shape.markName, {
        author: "Reviewer",
        date: "2026-09-09T00:00:00.000Z",
        revisionId: 31,
        moveKind: shape.moveKind,
      });
      const doc = schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("A"),
          schema.node("pageBreakRun", null, null, [change]),
          schema.text("B"),
        ]),
      ]);

      const blocks = toFlowBlocks(doc);

      if (shape.paginates) {
        expect(blocks.map((block) => block.kind)).toEqual([
          "paragraph",
          "pageBreak",
          "paragraph",
        ]);
        expect(blocks.at(1)).toMatchObject({
          kind: "pageBreak",
          isInsertion: true,
          changeAuthor: "Reviewer",
          changeDate: "2026-09-09T00:00:00.000Z",
          changeRevisionId: 31,
          pmStart: 2,
          pmEnd: 3,
        });
        return;
      }

      expect(blocks.map((block) => block.kind)).toEqual(["paragraph"]);
      const paragraph = blocks.at(0);
      if (paragraph?.kind !== "paragraph") {
        throw new Error("Expected paragraph");
      }
      expect(paragraph.runs).toEqual(
        expect.arrayContaining([
          expect.objectContaining({
            kind: "text",
            text: "",
            isDeletion: true,
            changeAuthor: "Reviewer",
            changeDate: "2026-09-09T00:00:00.000Z",
            changeRevisionId: 31,
            pmStart: 2,
            pmEnd: 3,
          }),
        ]),
      );
    },
  );

  test("page-break visibility controls pagination but preserves package boundaries", () => {
    for (const hidden of [false, true]) {
      const atom = schema
        .node("pageBreakRun")
        .mark(hidden ? [schema.mark("hidden")] : []);
      const doc = schema.node("doc", null, [
        schema.node("paragraph", { paraId: "AAAA0001" }, [
          schema.text("A"),
          atom,
          schema.text("B"),
        ]),
      ]);
      const blocks = toFlowBlocks(doc);
      expect(
        expectParagraphBlock(createFolioAIEditSnapshot(doc).blocks.at(0))
          .structuralBoundaries,
      ).toEqual([{ type: "pageBreak", offset: 1 }]);
      expect(blocks.map(({ kind }) => kind)).toEqual(
        hidden ? ["paragraph"] : ["paragraph", "pageBreak", "paragraph"],
      );
      if (hidden) {
        expect(expectParagraphFlowBlock(blocks.at(0)).runs).toMatchObject([
          { kind: "text", text: "A", pmStart: 1, pmEnd: 2 },
          { kind: "text", text: "B", pmStart: 3, pmEnd: 4 },
        ]);
      }
    }
  });

  test("inherits a parent deletion onto a page break nested in an inline content control", () => {
    const deletion = schema.mark("deletion", {
      author: "Reviewer",
      revisionId: 41,
      moveKind: "moveFrom",
    });
    const container = schema
      .node("sdt", null, [schema.node("pageBreakRun")])
      .mark([deletion]);
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [container]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual(["paragraph"]);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    expect(paragraph.runs).toEqual([
      expect.objectContaining({
        kind: "text",
        text: "",
        isDeletion: true,
        changeRevisionId: 41,
      }),
    ]);
  });

  test("inherits a parent move-from onto a page break nested in a structured field", () => {
    const moveFrom = schema.mark("deletion", {
      author: "Reviewer",
      revisionId: 42,
      moveKind: "moveFrom",
    });
    const field = schema
      .node(
        "structuredField",
        {
          fieldType: "REF",
          instruction: "REF target",
          displayText: "",
          fieldKind: "simple",
        },
        [schema.node("pageBreakRun")],
      )
      .mark([moveFrom]);
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [field]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual(["paragraph"]);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph");
    }
    expect(paragraph.runs).toEqual([
      expect.objectContaining({
        kind: "text",
        text: "",
        isDeletion: true,
        changeRevisionId: 42,
      }),
    ]);
  });

  for (const wrapper of [
    "structured field",
    "inline content control",
  ] as const) {
    test(`projects formatting and insertion marks from ${wrapper} across its page break`, () => {
      const insertion = schema.mark("insertion", {
        author: "Reviewer",
        date: "2026-09-10T00:00:00.000Z",
        revisionId: 43,
      });
      const wrapperMarks = [
        schema.mark("bold"),
        schema.mark("underline"),
        insertion,
      ];
      const children = [
        schema.text("A", [schema.mark("italic")]),
        schema.node("pageBreakRun"),
        schema.text("B"),
      ];
      const carrier =
        wrapper === "structured field"
          ? schema
              .node(
                "structuredField",
                {
                  fieldType: "REF",
                  instruction: "REF target",
                  displayText: "AB",
                  fieldKind: "simple",
                },
                children,
              )
              .mark(wrapperMarks)
          : schema.node("sdt", null, children).mark(wrapperMarks);
      const blocks = toFlowBlocks(
        schema.node("doc", null, [schema.node("paragraph", null, [carrier])]),
      );

      expect(blocks.map((block) => block.kind)).toEqual([
        "paragraph",
        "pageBreak",
        "paragraph",
      ]);
      const textRuns = blocks.flatMap((block) =>
        block.kind === "paragraph"
          ? block.runs.filter(
              (run) => run.kind === "text" && run.text.length > 0,
            )
          : [],
      );
      expect(textRuns).toEqual([
        expect.objectContaining({
          kind: "text",
          text: "A",
          bold: true,
          italic: true,
          underline: { style: "single" },
          isInsertion: true,
          changeAuthor: "Reviewer",
          changeRevisionId: 43,
        }),
        expect.objectContaining({
          kind: "text",
          text: "B",
          bold: true,
          underline: { style: "single" },
          isInsertion: true,
          changeAuthor: "Reviewer",
          changeRevisionId: 43,
        }),
      ]);
      expect(blocks.at(1)).toMatchObject({
        kind: "pageBreak",
        isInsertion: true,
        changeAuthor: "Reviewer",
        changeRevisionId: 43,
      });
    });

    test(`keeps ${wrapper} descendant revisions authoritative over inherited tracking`, () => {
      const insertion = schema.mark("insertion", {
        author: "Outer reviewer",
        revisionId: 44,
      });
      const deletion = schema.mark("deletion", {
        author: "Inner reviewer",
        revisionId: 45,
      });
      const children = [schema.node("pageBreakRun").mark([deletion])];
      const carrier =
        wrapper === "structured field"
          ? schema
              .node(
                "structuredField",
                {
                  fieldType: "REF",
                  instruction: "REF target",
                  displayText: "",
                  fieldKind: "simple",
                },
                children,
              )
              .mark([insertion])
          : schema.node("sdt", null, children).mark([insertion]);
      const blocks = toFlowBlocks(
        schema.node("doc", null, [schema.node("paragraph", null, [carrier])]),
      );

      expect(blocks.map((block) => block.kind)).toEqual(["paragraph"]);
      const paragraph = blocks.at(0);
      if (paragraph?.kind !== "paragraph") {
        throw new Error("Expected paragraph");
      }
      expect(paragraph.runs).toEqual([
        expect.objectContaining({
          kind: "text",
          text: "",
          isDeletion: true,
          changeAuthor: "Inner reviewer",
          changeRevisionId: 45,
        }),
      ]);
      expect(paragraph.runs.at(0)).not.toHaveProperty("isInsertion");
    });
  }

  test("propagates structured-field marks through every formatting-aware child kind", () => {
    const insertion = schema.mark("insertion", {
      author: "Reviewer",
      revisionId: 46,
    });
    const field = schema
      .node(
        "structuredField",
        {
          fieldType: "REF",
          instruction: "REF target",
          displayText: "A\uf06f1",
          fieldKind: "simple",
        },
        [
          schema.text("A"),
          schema.node("symbol", { font: "Wingdings", char: "F06F" }),
          schema.node("tab"),
          schema.node("image", {
            src: "data:image/png;base64,",
            width: 1,
            height: 1,
          }),
          schema.node("pageBreakRun"),
        ],
      )
      .mark([schema.mark("bold"), insertion]);
    const blocks = toFlowBlocks(
      schema.node("doc", null, [schema.node("paragraph", null, [field])]),
    );
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph before the page break");
    }

    expect(paragraph.runs.map(({ kind }) => kind)).toEqual([
      "text",
      "text",
      "tab",
      "image",
    ]);
    for (const run of paragraph.runs) {
      expect(run).toMatchObject({
        isInsertion: true,
        changeAuthor: "Reviewer",
        changeRevisionId: 46,
      });
    }
    for (const run of paragraph.runs.slice(0, 3)) {
      expect(run).toMatchObject({ bold: true });
    }
  });

  test("propagates inline content-control marks into nested field runs", () => {
    const insertion = schema.mark("insertion", {
      author: "Reviewer",
      revisionId: 47,
    });
    const field = schema.node("field", {
      fieldType: "PAGE",
      instruction: "PAGE",
      displayText: "1",
      fieldKind: "complex",
    });
    const contentControl = schema
      .node("sdt", null, [field])
      .mark([schema.mark("bold"), insertion]);
    const paragraph = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [contentControl]),
      ]),
    ).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph");
    }

    expect(paragraph.runs).toEqual([
      expect.objectContaining({
        kind: "field",
        bold: true,
        isInsertion: true,
        changeAuthor: "Reviewer",
        changeRevisionId: 47,
      }),
    ]);
  });

  test("keeps a break-only paragraph mark as a mapped layout carrier", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.node("pageBreakRun")]),
    ]);

    const compact = toFlowBlocks(doc);
    const split = toFlowBlocks(doc, { splitPageBreakAndParagraphMark: true });

    expect(compact.map((block) => block.kind)).toEqual([
      "pageBreak",
      "paragraph",
    ]);
    expect(
      expectParagraphFlowBlock(compact.at(1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBe(true);
    expect(
      expectParagraphFlowBlock(split.at(1)).attrs?.suppressEmptyParagraphHeight,
    ).toBeFalsy();
    expect(compact.at(0)).toMatchObject({ pmStart: 1, pmEnd: 2 });
    expect(compact.at(1)).toMatchObject({ pmStart: 2, pmEnd: 3 });
  });

  test("maps a command-inserted page break between adjacent text positions", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { listMarker: "1." }, [schema.text("AB")]),
    ]);
    let state = EditorState.create({ doc });
    state = state.apply(
      state.tr.setSelection(TextSelection.create(state.doc, 2)),
    );
    expect(
      insertPageBreak(state, (transaction) => {
        state = state.apply(transaction);
      }),
    ).toBe(true);

    const blocks = toFlowBlocks(state.doc);
    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
    ]);
    expect(blocks.at(0)).toMatchObject({
      kind: "paragraph",
      pmStart: 0,
      pmEnd: 2,
    });
    expect(blocks.at(1)).toMatchObject({
      kind: "pageBreak",
      pmStart: 2,
      pmEnd: 3,
    });
    expect(blocks.at(2)).toMatchObject({
      kind: "paragraph",
      pmStart: 3,
      pmEnd: 5,
    });
    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("1.");
    expect(
      expectParagraphFlowBlock(blocks.at(2)).attrs?.listMarker,
    ).toBeUndefined();
  });

  test("keeps alternating run and page-break order through the layout boundary", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("A"),
        schema.node("pageBreakRun"),
        schema.text("B"),
        schema.node("pageBreakRun"),
        schema.text("C"),
        schema.node("pageBreakRun"),
        schema.text("D"),
        schema.node("pageBreakRun"),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map(({ kind }) => kind)).toEqual([
      "paragraph",
      "pageBreak",
      "paragraph",
      "pageBreak",
      "paragraph",
      "pageBreak",
      "paragraph",
      "pageBreak",
    ]);
    expect(
      blocks
        .filter((block) => block.kind === "paragraph")
        .map(({ runs }) =>
          runs
            .flatMap((run) => (run.kind === "text" ? [run.text] : []))
            .join(""),
        ),
    ).toEqual(["A", "B", "C", "D"]);
    expect(
      blocks
        .filter((block) => block.kind === "pageBreak")
        .map(({ pmStart, pmEnd }) => [pmStart, pmEnd]),
    ).toEqual([
      [2, 3],
      [4, 5],
      [6, 7],
      [8, 9],
    ]);
  });

  test("keeps text-box anchors out of paragraph layout", () => {
    const paragraph = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("Before"),
          schema.node("textBoxAnchor", { anchorId: "paragraph:0" }),
          schema.text("After"),
        ]),
      ]),
    ).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph");
    }

    expect(paragraph.runs).toHaveLength(2);
    expect(
      paragraph.runs.flatMap((run) => (run.kind === "text" ? [run.text] : [])),
    ).toEqual(["Before", "After"]);
  });

  // A text box is placed as a unit, so a break inside it paginates nothing.
  // The run is still projected and still saved.
  test("lays out a text box containing a page-break run", () => {
    const doc = schema.node("doc", null, [
      schema.node("textBox", { width: 100 }, [
        schema.node("paragraph", null, [
          schema.text("Before"),
          schema.node("pageBreakRun"),
          schema.text("After"),
        ]),
      ]),
    ]);

    const textBox = toFlowBlocks(doc).at(0);
    expect(textBox?.kind).toBe("textBox");
  });

  test("retains the exact host paragraph for an extracted text box", () => {
    const anchorId = "paragraph:0";
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [
          schema.text("Before"),
          schema.node("textBoxAnchor", { anchorId }),
          schema.text("After"),
        ]),
        schema.node(
          "textBox",
          {
            width: 100,
            _docxPlacement: "inlineWithPrevious",
            _docxAnchorId: anchorId,
          },
          [schema.node("paragraph")],
        ),
      ]),
    );
    const paragraph = blocks.at(0);
    const textBox = blocks.at(1);
    if (paragraph?.kind !== "paragraph" || textBox?.kind !== "textBox") {
      throw new Error("Expected an owned text box after its host paragraph");
    }

    expect(Reflect.get(textBox, Symbol.for("stll.textBoxAnchorBlockId"))).toBe(
      paragraph.id,
    );
  });

  test("retains paragraph suppression and stamps the document hyphenation policy", () => {
    const paragraph = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", { suppressAutoHyphens: true }, [
          schema.text("Hyphenation"),
        ]),
      ]),
      {
        justificationCompatibility: { type: "legacy" },
        automaticHyphenation: {
          enabled: true,
          doNotHyphenateCaps: true,
          consecutiveLineLimit: 2,
        },
      },
    ).at(0);

    expect(paragraph).toMatchObject({
      kind: "paragraph",
      attrs: {
        suppressAutoHyphens: true,
        justificationCompatibility: { type: "legacy" },
        automaticHyphenation: {
          enabled: true,
          doNotHyphenateCaps: true,
          consecutiveLineLimit: 2,
        },
      },
    });
  });

  test("does not add a default list indent to an authored first-line position", () => {
    const paragraph = expectParagraphFlowBlock(
      toFlowBlocks(
        schema.node("doc", null, [
          schema.node(
            "paragraph",
            {
              numPr: { kind: "reference", numId: 1, ilvl: 0 },
              listMarker: "%1)",
              indentFirstLine: 780,
              tabs: [{ position: 1200, alignment: "left" }],
            },
            [schema.text("First item")],
          ),
        ]),
      ).at(0),
    );

    expect(paragraph.attrs?.indent).toEqual({ firstLine: 52 });
  });

  test("keeps the default indent for a list without authored positioning", () => {
    const paragraph = expectParagraphFlowBlock(
      toFlowBlocks(
        schema.node("doc", null, [
          schema.node(
            "paragraph",
            {
              numPr: { kind: "reference", numId: 1, ilvl: 1 },
              listMarker: "%1.%2.",
            },
            [schema.text("Nested item")],
          ),
        ]),
      ).at(0),
    );

    expect(paragraph.attrs?.indent).toEqual({ left: 96, hanging: 24 });
  });

  test("keeps an explicit list-marker bold override", () => {
    const paragraph = expectParagraphFlowBlock(
      toFlowBlocks(
        schema.node("doc", null, [
          schema.node(
            "paragraph",
            {
              numPr: { kind: "reference", numId: 1, ilvl: 0 },
              listMarker: "%1.",
              listMarkerFormatting: { bold: false },
            },
            [schema.text("List item")],
          ),
        ]),
      ).at(0),
    );

    expect(paragraph.attrs?.listMarkerFormatting?.bold).toBe(false);
  });

  test("preserves native frame wrap spacing on the positioned container", () => {
    const frame = {
      width: 3600,
      height: 1440,
      hSpace: 144,
      vSpace: 72,
      hAnchor: "page" as const,
      vAnchor: "text" as const,
      x: 720,
      y: 144,
      wrap: "around" as const,
    };
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", { _originalFormatting: { frame } }, [
          schema.text("First"),
        ]),
        schema.node("paragraph", { _originalFormatting: { frame } }, [
          schema.text("Second"),
        ]),
        schema.node("paragraph", null, [schema.text("Body")]),
      ]),
    );

    expect(blocks.map((block) => block.kind)).toEqual(["textBox", "paragraph"]);
    expect(blocks.at(0)).toMatchObject({
      kind: "textBox",
      width: 240,
      height: 96,
      displayMode: "float",
      wrapType: "square",
      position: {
        horizontal: { relativeTo: "page", posOffset: 457200 },
        vertical: { relativeTo: "paragraph", posOffset: 91440 },
      },
      content: [{ kind: "paragraph" }, { kind: "paragraph" }],
    });
    const textBox = blocks.at(0);
    expect(textBox?.kind).toBe("textBox");
    if (textBox?.kind !== "textBox") {
      return;
    }
    expect(textBox.distTop).toBeCloseTo(4.8);
    expect(textBox.distBottom).toBeCloseTo(4.8);
    expect(textBox.distLeft).toBeCloseTo(9.6);
    expect(textBox.distRight).toBeCloseTo(9.6);
  });

  // ECMA-376 §20.4.2.6: an inline object's `wp:effectExtent` is added to each
  // of its edges; on an anchor the position already locates the shape itself.
  describe("text box effect extent", () => {
    const EMU_PER_PX = 9525;
    const boxWithExtent = (wrapType: "inline" | "square") =>
      schema.node(
        "textBox",
        {
          width: 300,
          height: 100,
          wrapType,
          wrapEffectExtentSlots: {
            drawing: {
              left: 4 * EMU_PER_PX,
              top: 4 * EMU_PER_PX,
              right: 13 * EMU_PER_PX,
              bottom: 12 * EMU_PER_PX,
            },
          },
        },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      );
    const effectExtentOf = (wrapType: "inline" | "square") => {
      const block = toFlowBlocks(
        schema.node("doc", null, [boxWithExtent(wrapType)]),
      ).at(0);
      return block?.kind === "textBox" ? block.effectExtent : "not a text box";
    };

    test("an inline box carries its drawing's effect extent in pixels", () => {
      expect(effectExtentOf("inline")).toEqual({
        left: 4,
        top: 4,
        right: 13,
        bottom: 12,
      });
    });

    test("an anchored box is not offset by its effect extent", () => {
      expect(effectExtentOf("square")).toBeUndefined();
    });
  });

  // An inline drawing is run content of its paragraph (ECMA-376 §17.3.3), so
  // the paragraph a standalone box was lifted out of still places it.
  describe("text box host paragraph", () => {
    const hostedBox = (wrapType: "inline" | "square") =>
      schema.node(
        "textBox",
        {
          width: 300,
          height: 100,
          wrapType,
          _docxPlacement: "standalone",
          _docxHostParagraph: {
            alignment: "right",
            keepNext: true,
            spaceBefore: 120,
            spaceAfter: 200,
            indentLeft: 720,
          },
        },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      );
    const hostParagraphOf = (wrapType: "inline" | "square") => {
      const block = toFlowBlocks(
        schema.node("doc", null, [hostedBox(wrapType)]),
      ).at(0);
      return block?.kind === "textBox" ? block.hostParagraph : "not a text box";
    };

    test("an inline box carries its host paragraph's layout attributes", () => {
      expect(hostParagraphOf("inline")).toMatchObject({
        alignment: "right",
        keepNext: true,
        spacing: { before: 8, after: 200 / 15 },
        indent: { left: 48 },
      });
    });

    test("an anchored box does not take its host paragraph's line", () => {
      expect(hostParagraphOf("square")).toBeUndefined();
    });
  });

  test("preserves tables in text box source order and position space", () => {
    const first = schema.node("paragraph", null, [schema.text("Before")]);
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("Cell")]),
        ]),
      ]),
    ]);
    const last = schema.node("paragraph", null, [schema.text("After")]);
    const doc = schema.node("doc", null, [
      schema.node("textBox", { width: 240 }, [first, table, last]),
    ]);

    const textBox = toFlowBlocks(doc).at(0);
    if (textBox?.kind !== "textBox") {
      throw new Error("Expected text box block");
    }

    expect(textBox.content.map((block) => block.kind)).toEqual([
      "paragraph",
      "table",
      "paragraph",
    ]);
    expect(textBox.content.map((block) => block.pmStart)).toEqual([
      1,
      1 + first.nodeSize,
      1 + first.nodeSize + table.nodeSize,
    ]);
    expect(textBox.content.at(1)).toMatchObject({
      kind: "table",
      rows: [{ cells: [{ blocks: [{ kind: "paragraph" }] }] }],
    });
  });

  test("normalizes legacy center text-box alignment", () => {
    const doc = schema.node("doc", null, [
      schema.node("textBox", { width: 240, verticalAlign: "center" }, [
        schema.node("paragraph", null, [schema.text("Centered")]),
      ]),
    ]);

    expect(toFlowBlocks(doc).at(0)).toMatchObject({
      kind: "textBox",
      verticalAlign: "middle",
    });
  });

  test("keeps drop-cap frames in normal paragraph flow", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node(
          "paragraph",
          { _originalFormatting: { frame: { dropCap: "drop", lines: 3 } } },
          [schema.text("Opening paragraph")],
        ),
      ]),
    );

    expect(blocks.map((block) => block.kind)).toEqual(["paragraph"]);
  });

  test("does not paint an empty structural section-break paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Section content")]),
      schema.node("paragraph", {
        _sectionProperties: { sectionStart: "continuous" },
      }),
      schema.node("paragraph", null, [schema.text("Next section")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test("paints text in a paragraph that also ends a section", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { _sectionProperties: { sectionStart: "continuous" } },
        [schema.text("Section ending text")],
      ),
      schema.node("paragraph", null, [schema.text("Next section")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test("paints an empty list item that also ends a section", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        _sectionProperties: { sectionStart: "continuous" },
        numPr: { kind: "reference", numId: 1, ilvl: 0 },
        listMarker: "1.",
      }),
      schema.node("paragraph", null, [schema.text("Next section")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "sectionBreak",
      "paragraph",
    ]);
  });

  test("emits a structural break for a standalone column break paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("First column")]),
      schema.node("paragraph", null, [
        schema.node("hardBreak", { breakType: "column" }),
      ]),
      schema.node("paragraph", null, [schema.text("Second column")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "columnBreak",
      "paragraph",
    ]);
    expect(blocks.at(1)).toMatchObject({
      kind: "columnBreak",
      pmStart: 14,
      pmEnd: 17,
    });
  });

  test("emits a structural break before text after a leading column break", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("First column")]),
      schema.node("paragraph", null, [
        schema.node("hardBreak", { breakType: "column" }),
        schema.text("Second column"),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "paragraph",
      "columnBreak",
      "paragraph",
    ]);
    expect(blocks.at(1)).toMatchObject({
      kind: "columnBreak",
      pmStart: 15,
      pmEnd: 16,
    });
    expect(blocks.at(2)).toMatchObject({
      kind: "paragraph",
      runs: [{ kind: "text", text: "Second column" }],
    });
  });

  test("empty paragraph measurement uses direct paragraph-mark font metrics", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        styleId: "Heading6",
        outlineLevel: { kind: "heading", level: 0 },
        defaultTextFormatting: {
          fontSize: 22,
          fontFamily: { ascii: "Calibri" },
        },
        _originalFormatting: {
          styleId: "Heading6",
          runProperties: { fontSize: 2, fontFamily: { ascii: "Arial" } },
        },
      }),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.defaultFontSize).toBe(1);
    expect(paragraph.attrs?.defaultFontFamily).toBe("Arial");
    expect(paragraph.attrs?.outlineLevel).toEqual({
      kind: "heading",
      level: 0,
    });
    expect(paragraph.attrs?.reserveEmptyOutlineHeight).toBe(true);
  });

  test("whitespace-only paragraph measurement uses direct paragraph-mark font metrics", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: {
            fontSize: 22,
            fontFamily: { ascii: "Calibri" },
          },
          _originalFormatting: {
            runProperties: {
              fontSize: 16,
              fontFamily: { ascii: "Arial Narrow" },
            },
          },
        },
        [schema.text(" ")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.defaultFontSize).toBe(8);
    expect(paragraph.attrs?.defaultFontFamily).toBe("Arial Narrow");
  });

  test("preserves a larger complex-script paragraph-mark size for visible right-to-left lists", () => {
    const listParagraph = (attrs: Record<string, unknown>, text: string) =>
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: { fontSize: 21, fontSizeCs: 22 },
          listIsBullet: true,
          listMarker: "\u2022",
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          ...attrs,
        },
        [schema.text(text)],
      );
    const ordinaryParagraph = schema.node(
      "paragraph",
      {
        defaultTextFormatting: { fontSize: 21, fontSizeCs: 22 },
        direction: { source: "manual", value: "rtl" },
      },
      [schema.text("Ordinary paragraph")],
    );

    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        listParagraph(
          { direction: { source: "manual", value: "rtl" } },
          "Right-to-left item",
        ),
        listParagraph({}, "Left-to-right item"),
        ordinaryParagraph,
      ]),
    );

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.defaultFontSize).toBe(
      10.5,
    );
    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listParagraphMarkFontSize,
    ).toBe(11);
    expect(
      expectParagraphFlowBlock(blocks.at(1)).attrs?.listParagraphMarkFontSize,
    ).toBeUndefined();
    expect(
      expectParagraphFlowBlock(blocks.at(2)).attrs?.listParagraphMarkFontSize,
    ).toBeUndefined();
  });

  test("does not reserve extra outline height away from the start of the story", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("content")]),
        schema.node("paragraph", {
          outlineLevel: { kind: "heading", level: 0 },
        }),
      ]),
    );

    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.outlineLevel).toEqual({
      kind: "heading",
      level: 0,
    });
    expect(
      expectParagraphFlowBlock(blocks.at(1)).attrs?.reserveEmptyOutlineHeight,
    ).toBeUndefined();
  });

  test("ignores a null outline attribute at the layout boundary", () => {
    const paragraph = expectParagraphFlowBlock(
      toFlowBlocks(
        schema.node("doc", null, [
          schema.node("paragraph", { outlineLevel: null }),
        ]),
      ).at(0),
    );

    expect(paragraph.attrs?.outlineLevel).toBeUndefined();
    expect(paragraph.attrs?.reserveEmptyOutlineHeight).toBeUndefined();
  });

  test("marks direct formatting on an empty paragraph for spacing layout", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        spaceAfter: 200,
        _originalFormatting: { indentLeft: 720 },
      }),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.hasDirectParagraphFormatting).toBe(true);
  });

  test("does not mark a bare empty paragraph as directly formatted", () => {
    const doc = schema.node("doc", null, [schema.node("paragraph")]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.hasDirectParagraphFormatting).toBeUndefined();
  });

  test("tracks paragraph-mark character styling separately from paragraph formatting", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", {
        _originalFormatting: { runProperties: { fontSize: 24 } },
      }),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.hasDirectParagraphFormatting).toBeUndefined();
    expect(paragraph.attrs?.hasDirectParagraphMarkFormatting).toBe(true);
  });

  test("does not mark an empty paragraph-mark property bag as directly formatted", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { _originalFormatting: { runProperties: {} } }),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.hasDirectParagraphMarkFormatting).toBeUndefined();
  });

  test("preserves Word rendered-page-break hints for layout", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { renderedPageBreakBefore: true }, [
        schema.text("Next page"),
      ]),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.renderedPageBreakBefore).toBe(true);
  });

  test("preserves a cached page boundary inside a paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("First page"),
        schema.node("renderedPageBreak"),
        schema.text("Second page"),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      return;
    }
    expect(paragraph.runs.map((run) => run.kind)).toEqual([
      "text",
      "renderedPageBreak",
      "text",
    ]);
  });

  test("does not duplicate a leading cached page boundary in flow runs", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { renderedPageBreakBefore: true }, [
        schema.node("renderedPageBreak"),
        schema.text("Next page"),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      return;
    }
    expect(paragraph.attrs?.renderedPageBreakBefore).toBe(true);
    expect(paragraph.runs.map((run) => run.kind)).toEqual(["text"]);
  });

  test("assigns stable block ids for repeated conversions of the same document", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("First paragraph")]),
      schema.node("paragraph", null, [schema.text("Second paragraph")]),
    ]);

    const first = toFlowBlocks(doc).map((block) => block.id);
    const second = toFlowBlocks(doc).map((block) => block.id);

    expect(second).toEqual(first);
  });

  test("carries stable PM paraId onto paragraph blocks", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { paraId: "1A2B3C4D" }, [
        schema.text("Locate me"),
      ]),
    ]);
    const para = toFlowBlocks(doc)[0];
    expect(para?.kind).toBe("paragraph");
    if (para?.kind === "paragraph") {
      expect(para.paraId).toBe("1A2B3C4D");
    }
  });

  test("groups consecutive page-anchored frame paragraphs into one positioned container", () => {
    const frame = {
      width: 1440,
      height: 720,
      hAnchor: "page" as const,
      vAnchor: "page" as const,
      x: 720,
      y: 1440,
      wrap: "around" as const,
    };
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { _originalFormatting: { frame } }, [
        schema.text("first"),
      ]),
      schema.node("paragraph", { _originalFormatting: { frame } }, [
        schema.text("second"),
      ]),
      schema.node("paragraph", null, [schema.text("body")]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual(["textBox", "paragraph"]);
    const framed = blocks.at(0);
    if (framed?.kind !== "textBox") {
      throw new Error("Expected grouped paragraph frame");
    }
    expect(framed).toMatchObject({
      width: 96,
      height: 48,
      margins: { top: 0, right: 0, bottom: 0, left: 0 },
      displayMode: "float",
      wrapType: "square",
      position: {
        horizontal: { relativeTo: "page", posOffset: 457_200 },
        vertical: { relativeTo: "page", posOffset: 914_400 },
      },
    });
    expect(
      framed.content.map((contentBlock) =>
        contentBlock.kind === "paragraph" ? contentBlock.runs.at(0) : undefined,
      ),
    ).toMatchObject([
      { kind: "text", text: "first" },
      { kind: "text", text: "second" },
    ]);
  });

  test("keeps an omitted paragraph-frame width intrinsic", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _originalFormatting: {
            frame: { hAnchor: "margin", xAlign: "right", wrap: "around" },
          },
        },
        [schema.text("frame")],
      ),
    ]);

    const framed = toFlowBlocks(doc).at(0);

    expect(framed).toMatchObject({
      kind: "textBox",
      width: 0,
      widthMode: "intrinsic",
      autoFit: "shape",
      textWrap: "none",
      position: { horizontal: { relativeTo: "margin", align: "right" } },
    });
  });

  test("keeps page-anchored frames in one wrap set across an empty anchor paragraph", () => {
    const frame = {
      width: 1440,
      height: 720,
      hAnchor: "page" as const,
      vAnchor: "page" as const,
      x: 720,
      y: 1440,
      wrap: "around" as const,
    };
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { _originalFormatting: { frame } }, [
        schema.text("left"),
      ]),
      schema.node("paragraph", { paragraphStyle: "Anchor" }),
      schema.node(
        "paragraph",
        { _originalFormatting: { frame: { ...frame, x: 2880 } } },
        [schema.text("right")],
      ),
      schema.node("paragraph", null, [schema.text("body")]),
    ]);

    const blocks = toFlowBlocks(doc);
    const left = blocks.at(0);
    const right = blocks.at(2);

    expect(blocks.map((block) => block.kind)).toEqual([
      "textBox",
      "paragraph",
      "textBox",
      "paragraph",
    ]);
    expect(left?.kind).toBe("textBox");
    expect(right?.kind).toBe("textBox");
    if (left?.kind === "textBox" && right?.kind === "textBox") {
      expect(getTextBoxGroupId(right)).toBe(getTextBoxGroupId(left));
    }
  });

  test("rejects malformed paragraph attrs at the layout boundary", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { lineSpacing: "240" }, [
        schema.text("Invalid paragraph"),
      ]),
    ]);

    expect(() => toFlowBlocks(doc)).toThrow("paragraph.attrs.lineSpacing");
  });

  test("rejects malformed mark attrs at the layout boundary", () => {
    const fontSize = schema.mark("fontSize", { size: "large" });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Invalid mark", [fontSize])]),
    ]);

    expect(() => toFlowBlocks(doc)).toThrow("fontSize.attrs.size");
  });

  test("rejects malformed field and math attrs at the layout boundary", () => {
    const fieldDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("field", {
          fieldType: "NOT_A_FIELD",
          instruction: " PAGE ",
          displayText: "1",
          fieldKind: "simple",
        }),
      ]),
    ]);
    const mathDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("math", {
          display: "inline",
          ommlXml: 42,
          plainText: "x",
        }),
      ]),
    ]);

    expect(() => toFlowBlocks(fieldDoc)).toThrow("field.attrs.fieldType");
    expect(() => toFlowBlocks(mathDoc)).toThrow("math.attrs.ommlXml");
  });

  test("rejects malformed shape and text box attrs at the layout boundary", () => {
    const shapeDoc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.node("shape", { width: "wide" })]),
    ]);
    const textBoxDoc = schema.node("doc", null, [
      schema.node("textBox", { width: "wide" }, [
        schema.node("paragraph", null, [schema.text("Invalid text box")]),
      ]),
    ]);

    expect(() => toFlowBlocks(shapeDoc)).toThrow("shape.attrs.width");
    expect(() => toFlowBlocks(textBoxDoc)).toThrow("textBox.attrs.width");
  });

  test("does not convert absent paragraph spacing defaults to zero line height", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("First paragraph")]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = expectParagraphFlowBlock(blocks.at(0));

    expect(paragraph.attrs?.spacing).toBeUndefined();
    expect(paragraph.attrs?.indent).toBeUndefined();
  });

  test("surfaces auto spacing (beforeAutospacing/afterAutospacing) as 14pt for pagination", () => {
    // eigenpal/docx-editor#823: the paged layout reads spacing from the flow
    // block, so auto spacing must override the imported before/after (Word
    // writes `0`) and render the 14pt auto gap while still unedited.
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 0,
          spaceAfter: 0,
          _originalFormatting: {
            beforeAutospacing: true,
            afterAutospacing: true,
            spaceBefore: 0,
            spaceAfter: 0,
          },
          _autospacingBase: { before: 0, after: 0 },
        },
        [schema.text("auto-spaced")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(AUTO_PARAGRAPH_SPACING_PX);
    expect(paragraph.attrs?.spacing?.after).toBe(AUTO_PARAGRAPH_SPACING_PX);
    expect(paragraph.attrs?.automaticSpacing).toEqual({
      before: true,
      after: true,
    });
  });

  test("keeps the stated spacing when automatic paragraph spacing is off", () => {
    // w:doNotUseHTMLParagraphAutoSpacing: the autospacing flags give nothing,
    // so each side keeps the measurement it states (100 and 300 twips).
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 100,
          spaceAfter: 300,
          _originalFormatting: {
            beforeAutospacing: true,
            afterAutospacing: true,
            spaceBefore: 100,
            spaceAfter: 300,
          },
          _autospacingBase: { before: 100, after: 300 },
        },
        [schema.text("fixed spacing")],
      ),
    ]);

    const paragraph = toFlowBlocks(doc, {
      doNotUseHTMLParagraphAutoSpacing: true,
    }).at(0);
    if (paragraph?.kind !== "paragraph") throw new Error("no paragraph");

    expect(paragraph.attrs?.spacing?.before).toBeCloseTo(100 / 15, 6);
    expect(paragraph.attrs?.spacing?.after).toBe(20);
    expect(paragraph.attrs?.automaticSpacing).toBeUndefined();
  });

  test("an explicit spacing edit overrides imported auto-spacing (#823)", () => {
    // Imported with before=0 + beforeAutospacing; the editor then set 240 twips.
    // The edit must win over the now-stale auto-spacing flag.
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 240, // edited away from the imported 0
          _originalFormatting: {
            beforeAutospacing: true,
            spaceBefore: 0,
          },
          _autospacingBase: { before: 0 },
        },
        [schema.text("edited")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(16); // 240 twips, not the 14pt auto gap
    expect(paragraph.attrs?.automaticSpacing).toBeUndefined();
  });

  test("auto spacing still applies when a style supplies spacing the import lacked (#823)", () => {
    // beforeAutospacing with no DIRECT w:before; a style/default placed 200
    // twips into the PM attr. The untouched paragraph is not an edit, so the
    // auto gap must still win over the inherited value.
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 200, // inherited from a style, not a user edit
          _originalFormatting: { beforeAutospacing: true }, // no direct spaceBefore
          _autospacingBase: { before: 200 },
        },
        [schema.text("inherited")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(AUTO_PARAGRAPH_SPACING_PX);
  });

  test("auto spacing applies when the auto flag itself came from a style (#823)", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 200,
          _originalFormatting: { styleId: "AutoSpacing" },
          _autospacingBase: { before: 200 },
        },
        [schema.text("style auto")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(AUTO_PARAGRAPH_SPACING_PX);
  });

  test("an edit overrides auto spacing when the import baseline came from a style (#823)", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 240,
          _originalFormatting: { beforeAutospacing: true },
          _autospacingBase: { before: 200 },
        },
        [schema.text("edited inherited spacing")],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(16);
  });

  test("keeps auto spacing on an empty paragraph by marking it explicit (#823)", () => {
    // An imported empty paragraph whose only spacing is auto-spacing must keep
    // the 14pt gap; without `spacingExplicit` the empty-paragraph collapse
    // rule in the layout engine would suppress it.
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _originalFormatting: {
            beforeAutospacing: true,
            afterAutospacing: true,
          },
          _autospacingBase: { before: null, after: null },
        },
        [],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(AUTO_PARAGRAPH_SPACING_PX);
    expect(paragraph.attrs?.spacingExplicit?.before).toBe(true);
    expect(paragraph.attrs?.spacingExplicit?.after).toBe(true);
  });

  test("keeps document-default spacing on an empty paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceAfter: 160,
          spacingFromDocDefaults: { after: true },
        },
        [],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.after).toBe(160 / 15);
    expect(paragraph.attrs?.spacingExplicit?.after).toBe(true);
  });

  test("keeps implicit default-style spacing on an empty paragraph", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          spaceBefore: 120,
          spaceAfter: 160,
          spacingFromImplicitDefaultStyle: { before: true, after: true },
        },
        [],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.spacing?.before).toBe(120 / 15);
    expect(paragraph.attrs?.spacing?.after).toBe(160 / 15);
    expect(paragraph.attrs?.spacingExplicit).toEqual({
      before: true,
      after: true,
    });
  });

  test("suppresses empty hidden list paragraphs and their markers", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          defaultTextFormatting: { hidden: true },
          listMarker: "1.",
          listIsBullet: false,
        },
        [],
      ),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.suppressEmptyParagraphHeight).toBe(true);
    expect(paragraph.attrs?.listMarkerHidden).toBe(true);
  });

  test("suppresses a paragraph whose mark and text runs are hidden", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { defaultTextFormatting: { hidden: true } }, [
        schema.text("Internal drafting note", [
          requireMarkType(schema, "hidden").create(),
        ]),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      return;
    }
    expect(paragraph.runs).toMatchObject([
      { kind: "text", text: "Internal drafting note", hidden: true },
    ]);
    expect(paragraph.attrs?.suppressEmptyParagraphHeight).toBe(true);
  });

  test("keeps a line when either its paragraph mark or a text run remains visible", () => {
    const hidden = requireMarkType(schema, "hidden").create();
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Hidden text", [hidden])]),
      schema.node("paragraph", { defaultTextFormatting: { hidden: true } }, [
        schema.text("Hidden", [hidden]),
        schema.text(" visible"),
      ]),
    ]);

    const paragraphs = toFlowBlocks(doc).filter(
      (block) => block.kind === "paragraph",
    );

    expect(
      paragraphs.map(
        (paragraph) => paragraph.attrs?.suppressEmptyParagraphHeight,
      ),
    ).toEqual([undefined, undefined]);
  });

  test("suppresses a paintless imported page-break carrier", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { _pageBreakCarrier: true, spaceBefore: 360 }),
    ]);

    const paragraph = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(paragraph.attrs?.suppressEmptyParagraphHeight).toBe(true);
  });

  test("keeps authored empty paragraphs and visible break-carrier markers", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { spaceBefore: 360 }),
      schema.node("paragraph", { _pageBreakCarrier: true, listMarker: "1." }),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
    expect(
      expectParagraphFlowBlock(blocks.at(1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("preserves explicit automatic line spacing", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", { lineSpacing: 240, lineSpacingRule: "auto" }, [
        schema.text("First paragraph"),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = expectParagraphFlowBlock(blocks.at(0));

    expect(paragraph.attrs?.spacing).toEqual({
      line: 1,
      lineRule: "auto",
      lineUnit: "multiplier",
    });
  });
});

describe("toFlowBlocks math run formatting", () => {
  test("uses inherited run marks when the equation has no shared run size", () => {
    const fontSize = schema.mark("fontSize", { size: 24 });
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node(
          "math",
          {
            display: "inline",
            ommlXml:
              '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>',
            plainText: "x",
          },
          null,
          [fontSize],
        ),
      ]),
    ]);
    const paragraph = toFlowBlocks(doc).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "math",
      fontSize: 12,
    });
  });

  test("inherits paragraph run size from the document model through layout", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "MathSize",
              type: "paragraph",
              rPr: { fontSize: 24 },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { styleId: "MathSize" },
              content: [
                {
                  type: "mathEquation",
                  display: "inline",
                  ommlXml:
                    '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>',
                  plainText: "x",
                },
              ],
            },
          ],
        },
      },
    };
    const blocks = toFlowBlocks(toProseDoc(document));
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "math",
      fontSize: 12,
    });
  });

  test("uses the shared explicit OMML run size without changing its source", () => {
    const ommlXml =
      '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" ' +
      'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>x</m:t></m:r>' +
      '<m:r><w:rPr><w:sz w:val="24"/></w:rPr><m:t>y</m:t></m:r></m:oMath>';
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("math", {
          display: "inline",
          ommlXml,
          plainText: "xy",
        }),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const math = paragraph.runs.at(0);
    expect(math).toMatchObject({
      kind: "math",
      fontSize: 12,
      ommlXml,
    });
  });
});

describe("toFlowBlocks line breaks", () => {
  test("a line break keeps the size and family of its run", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("hardBreak", null, undefined, [
          schema.mark("fontSize", { size: 40 }),
          schema.mark("fontFamily", { ascii: "Arial", hAnsi: "Arial" }),
        ]),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);
    expect(paragraph?.kind === "paragraph" && paragraph.runs).toMatchObject([
      { kind: "lineBreak", fontSize: 20, fontFamily: "Arial" },
    ]);
  });
});

describe("toFlowBlocks field handling", () => {
  test("projects hard breaks inside structured field results into layout", () => {
    const field = schema.node(
      "structuredField",
      {
        fieldType: "REF",
        instruction: "REF target",
        displayText: "One\nTwo",
        fieldKind: "simple",
      },
      [schema.text("One"), schema.node("hardBreak"), schema.text("Two")],
    );
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [field]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.map((run) => run.kind)).toEqual([
      "text",
      "lineBreak",
      "text",
    ]);
    expect(paragraph.runs[0]).toMatchObject({
      text: "One",
      pmStart: 2,
      pmEnd: 5,
    });
    expect(paragraph.runs[1]).toMatchObject({
      pmStart: 5,
      pmEnd: 6,
    });
    expect(paragraph.runs[2]).toMatchObject({
      text: "Two",
      pmStart: 6,
      pmEnd: 9,
    });
  });

  test("keeps dynamically-rendered field types distinct in layout runs", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("field", {
          fieldType: "PAGE",
          instruction: " PAGE ",
          displayText: "1",
          fieldKind: "simple",
        }),
        schema.text(" / "),
        schema.node("field", {
          fieldType: "NUMPAGES",
          instruction: " NUMPAGES ",
          displayText: "5",
          fieldKind: "simple",
        }),
        schema.text(" "),
        schema.node("field", {
          fieldType: "DATE",
          instruction: ' DATE \\@ "d MMMM yyyy" ',
          displayText: "29 April 2026",
          fieldKind: "simple",
        }),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "field",
      fieldType: "PAGE",
      fallback: "1",
    });
    expect(paragraph.runs.at(2)).toMatchObject({
      kind: "field",
      fieldType: "NUMPAGES",
      fallback: "5",
    });
    expect(paragraph.runs.at(4)).toMatchObject({
      kind: "field",
      fieldType: "DATE",
      fallback: "29 April 2026",
    });
  });

  test("preserves cached text for field types that are not recomputed by layout", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node("field", {
          fieldType: "MERGEFIELD",
          instruction: ' MERGEFIELD "Client Name" \\* MERGEFORMAT ',
          displayText: "Acme s.r.o.",
          fieldKind: "simple",
        }),
        schema.text(" "),
        schema.node("field", {
          fieldType: "REF",
          instruction: " REF _Ref123 \\h ",
          displayText: "Clause 4.2",
          fieldKind: "complex",
        }),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);

    expect(paragraph?.kind).toBe("paragraph");
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "field",
      fieldType: "OTHER",
      fallback: "Acme s.r.o.",
    });
    expect(paragraph.runs.at(2)).toMatchObject({
      kind: "field",
      fieldType: "OTHER",
      fallback: "Clause 4.2",
    });
  });

  // Regression: PAGE field rendered with the painter's default font/colour
  // (eigenpal #575) when the bridge skipped extractRunFormatting for field
  // nodes. Word renders a field result with the result run's own w:rPr, so
  // marks attached to the field node must land on the FieldRun.
  test("propagates field-node character marks to the FieldRun formatting", () => {
    const bold = schema.marks["bold"]?.create();
    // fontSize mark stores half-points (the OOXML <w:sz>) — 28 = 14pt.
    const fontSize = schema.marks["fontSize"]?.create({ size: 28 });
    const textColor = schema.marks["textColor"]?.create({ rgb: "FF0000" });
    if (!bold || !fontSize || !textColor) {
      throw new Error("Expected bold/fontSize/textColor marks in schema");
    }
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.node(
          "field",
          {
            fieldType: "PAGE",
            instruction: " PAGE ",
            displayText: "1",
            fieldKind: "simple",
          },
          undefined,
          [bold, fontSize, textColor],
        ),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const fieldRun = paragraph.runs.at(0);
    if (fieldRun?.kind !== "field") {
      throw new Error("Expected field run");
    }

    expect(fieldRun.bold).toBe(true);
    expect(fieldRun.fontSize).toBe(14);
    expect(fieldRun.color).toBe("#FF0000");
  });
});

describe("toFlowBlocks TOC hyperlink style strip", () => {
  // Regression eigenpal #566: in TOCx paragraphs, Word renders hyperlinks in
  // the paragraph's own colour (no blue + underline). Without stripping the
  // resolved Hyperlink character-style here, the painter's link fallback
  // applies blue + underline and TOC entries look like web links.
  test("strips resolved color/underline on hyperlink text in a TOC paragraph", () => {
    const linkMark = schema.marks["hyperlink"]?.create({
      href: "#_Toc1",
    });
    const underline = schema.marks["underline"]?.create({ style: "single" });
    const textColor = schema.marks["textColor"]?.create({ rgb: "0563C1" });
    if (!linkMark || !underline || !textColor) {
      throw new Error("Expected hyperlink/underline/textColor marks");
    }

    const doc = schema.node("doc", null, [
      schema.node("paragraph", { styleId: "TOC1" }, [
        schema.text("Section 1", [linkMark, underline, textColor]),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const run = paragraph.runs.at(0);
    if (run?.kind !== "text") {
      throw new Error("Expected text run");
    }

    expect(run.hyperlink?.href).toBe("#_Toc1");
    expect(run.hyperlink?.noDefaultStyle).toBe(true);
    expect(run.color).toBeUndefined();
    expect(run.underline).toBeUndefined();
  });

  test("recognizes a localized TOC style id from its canonical style name", () => {
    const document: Document = {
      package: {
        styles: {
          styles: [
            {
              styleId: "LocalizedBody",
              type: "paragraph",
              default: true,
            },
            {
              styleId: "LocalizedTocEntry",
              type: "paragraph",
              name: "toc 1",
              basedOn: "LocalizedBody",
            },
            {
              styleId: "LocalizedLink",
              type: "character",
              name: "Hyperlink",
              rPr: {
                color: { rgb: "654321" },
                underline: { style: "single" },
              },
            },
          ],
        },
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { styleId: "LocalizedTocEntry" },
              content: [
                {
                  type: "hyperlink",
                  anchor: "generic-section",
                  children: [
                    {
                      type: "run",
                      formatting: { styleId: "LocalizedLink" },
                      content: [{ type: "text", text: "Generic entry" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const blocks = toFlowBlocks(
      toProseDoc(document, { styles: document.package.styles }),
    );
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const run = paragraph.runs.at(0);
    if (run?.kind !== "text") {
      throw new Error("Expected text run");
    }

    expect(run.hyperlink?.noDefaultStyle).toBe(true);
    expect(run.color).toBeUndefined();
    expect(run.underline).toBeUndefined();
  });

  // The page-number end of a TOC entry is a PAGEREF field inside the
  // hyperlink — the strip must reach field runs too, not just text runs.
  test("strips resolved color/underline on a field run inside a TOC paragraph", () => {
    const linkMark = schema.marks["hyperlink"]?.create({
      href: "#_Toc1",
    });
    const underline = schema.marks["underline"]?.create({ style: "single" });
    const textColor = schema.marks["textColor"]?.create({ rgb: "0563C1" });
    if (!linkMark || !underline || !textColor) {
      throw new Error("Expected hyperlink/underline/textColor marks");
    }

    const doc = schema.node("doc", null, [
      schema.node("paragraph", { styleId: "TOC2" }, [
        schema.node(
          "field",
          {
            fieldType: "PAGEREF",
            instruction: " PAGEREF _Toc1 \\h ",
            displayText: "5",
            fieldKind: "complex",
          },
          undefined,
          [linkMark, underline, textColor],
        ),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const fieldRun = paragraph.runs.at(0);
    if (fieldRun?.kind !== "field") {
      throw new Error("Expected field run");
    }

    expect(fieldRun.hyperlink?.noDefaultStyle).toBe(true);
    expect(fieldRun.color).toBeUndefined();
    expect(fieldRun.underline).toBeUndefined();
  });

  // Non-TOC paragraphs must NOT be stripped — Word still renders normal-body
  // hyperlinks with the Hyperlink character style (blue + underline).
  test("does not strip hyperlinks in non-TOC paragraphs", () => {
    const linkMark = schema.marks["hyperlink"]?.create({
      href: "https://example.com",
    });
    const underline = schema.marks["underline"]?.create({ style: "single" });
    const textColor = schema.marks["textColor"]?.create({ rgb: "0563C1" });
    if (!linkMark || !underline || !textColor) {
      throw new Error("Expected hyperlink/underline/textColor marks");
    }

    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        schema.text("body link", [linkMark, underline, textColor]),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const run = paragraph.runs.at(0);
    if (run?.kind !== "text") {
      throw new Error("Expected text run");
    }

    expect(run.hyperlink?.noDefaultStyle).toBeUndefined();
    expect(run.color).toBeDefined();
    expect(run.underline).toBeDefined();
  });

  // TOC, TOC1..TOC9 should all match. TOCHeading (Word's TOC title) is its
  // own styleId and is NOT a TOC entry — no strip.
  test("recognizes standard TOC style ids but not TOCHeading", () => {
    const linkMark = schema.marks["hyperlink"]?.create({ href: "#x" });
    if (!linkMark) {
      throw new Error("Expected hyperlink mark");
    }
    const docFor = (styleId: string) =>
      schema.node("doc", null, [
        schema.node("paragraph", { styleId }, [schema.text("x", [linkMark])]),
      ]);
    const firstRunHyperlinkStripped = (styleId: string) => {
      const blocks = toFlowBlocks(docFor(styleId));
      const para = blocks.at(0);
      if (para?.kind !== "paragraph") {
        throw new Error("Expected paragraph block");
      }
      const run = para.runs.at(0);
      if (run?.kind !== "text") {
        throw new Error("Expected text run");
      }
      return run.hyperlink?.noDefaultStyle === true;
    };

    expect(firstRunHyperlinkStripped("TOC")).toBe(true);
    expect(firstRunHyperlinkStripped("TOC1")).toBe(true);
    expect(firstRunHyperlinkStripped("toc3")).toBe(true);
    expect(firstRunHyperlinkStripped("TOCHeading")).toBe(false);
    expect(firstRunHyperlinkStripped("Normal")).toBe(false);
  });
});

describe("toFlowBlocks hyperlink identity", () => {
  const getHyperlinkIndexes = (document: Document): (number | undefined)[] => {
    const paragraphs = toFlowBlocks(toProseDoc(document)).filter(
      (block) => block.kind === "paragraph",
    );
    return paragraphs.flatMap((paragraph) =>
      paragraph.runs.flatMap((run) =>
        run.hyperlink ? [getHyperlinkInstanceIndex(run.hyperlink)] : [],
      ),
    );
  };

  test("keeps adjacent same-target imported hyperlinks distinct", () => {
    const href = "https://example.test";
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { bidi: true },
              content: [
                {
                  type: "hyperlink",
                  href,
                  children: [
                    { type: "run", content: [{ type: "text", text: href }] },
                  ],
                },
                {
                  type: "hyperlink",
                  href,
                  children: [
                    { type: "run", content: [{ type: "text", text: "رابط" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    const paragraph = toFlowBlocks(toProseDoc(document)).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const hyperlinks = paragraph.runs.flatMap((run) =>
      run.hyperlink ? [run.hyperlink] : [],
    );

    expect(hyperlinks.map(getHyperlinkInstanceIndex)).toEqual([0, 1]);
    expect(JSON.stringify(paragraph)).not.toContain("HyperlinkIndex");
  });

  test("keeps one imported hyperlink grouped across formatting splits", () => {
    const href = "https://example.test";
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "hyperlink",
                  href,
                  children: [
                    {
                      type: "run",
                      content: [{ type: "text", text: "https://example." }],
                    },
                    {
                      type: "run",
                      formatting: { bold: true },
                      content: [{ type: "text", text: "test" }],
                    },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    expect(getHyperlinkIndexes(document)).toEqual([0, 0]);
  });

  test("allocates distinct identities through nested inline SDTs", () => {
    const href = "https://example.test";
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              content: [
                {
                  type: "hyperlink",
                  href,
                  children: [
                    { type: "run", content: [{ type: "text", text: href }] },
                  ],
                },
                {
                  type: "inlineSdt",
                  properties: { sdtType: "richText" },
                  content: [
                    {
                      type: "hyperlink",
                      href,
                      children: [
                        {
                          type: "run",
                          content: [{ type: "text", text: "رابط" }],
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

    expect(getHyperlinkIndexes(document)).toEqual([0, 1]);
  });

  test("shares carrier identity across revision boundaries only when all non-identity attributes match", () => {
    const left = {
      type: "hyperlink",
      href: "https://example.test",
      tooltip: "original",
      rId: "rId1",
      target: "_self",
      history: true,
      docLocation: "original",
      children: [{ type: "run", content: [{ type: "text", text: "left" }] }],
    } as const satisfies Hyperlink;
    const right = {
      ...left,
      children: [{ type: "run", content: [{ type: "text", text: "رابط" }] }],
    } as const satisfies Hyperlink;
    const insertion = (links: Hyperlink[]) =>
      ({
        type: "insertion",
        info: { id: 1, author: "Reviewer" },
        content: links,
      }) as const;
    const documentWith = (content: Paragraph["content"]): Document =>
      ({
        package: { document: { content: [{ type: "paragraph", content }] } },
      }) as const;
    const boundaryWith = (inserted: Hyperlink) =>
      documentWith([left, insertion([inserted])]);

    expect(getHyperlinkIndexes(boundaryWith(right))).toEqual([0, 0]);

    // Every payload attribute needs a negative boundary case when the mark grows.
    const changedAttributes = HYPERLINK_ATTRIBUTE_CHANGES;
    expect(Object.keys(changedAttributes).sort()).toEqual(
      Object.keys(schema.marks["hyperlink"]?.spec.attrs ?? {})
        .filter((name) => name !== "_docxHyperlinkIndex")
        .sort(),
    );
    for (const changed of Object.values(changedAttributes)) {
      expect(
        getHyperlinkIndexes(boundaryWith({ ...right, ...changed })),
      ).toEqual([0, 1]);
    }

    expect(getHyperlinkIndexes(documentWith([left, right]))).toEqual([0, 1]);
    expect(
      getHyperlinkIndexes(documentWith([insertion([left, right])])),
    ).toEqual([0, 1]);
  });

  test("keeps identities distinct when run-in paragraphs merge", () => {
    const href = "https://example.test";
    const document: Document = {
      package: {
        document: {
          content: [
            {
              type: "paragraph",
              formatting: { runInWithNext: true },
              content: [
                {
                  type: "hyperlink",
                  href,
                  children: [
                    { type: "run", content: [{ type: "text", text: href }] },
                  ],
                },
              ],
            },
            {
              type: "paragraph",
              content: [
                {
                  type: "hyperlink",
                  href,
                  children: [
                    { type: "run", content: [{ type: "text", text: "رابط" }] },
                  ],
                },
              ],
            },
          ],
        },
      },
    };

    expect(getHyperlinkIndexes(document)).toEqual([0, 1]);
  });
});

describe("toFlowBlocks table cell formatting", () => {
  // A `w:br w:type="page"` in a table cell does not break the page, wherever
  // it stands in the cell: the row stays in the table's flow.
  test.each([
    { name: "ordinary", rowAttrs: null },
    {
      name: "cantSplit",
      rowAttrs: { _originalFormatting: { cantSplit: true } },
    },
  ])(
    "does not turn a leading page-break run into a $name row boundary",
    ({ rowAttrs }) => {
      const doc = schema.node("doc", null, [
        schema.node("table", null, [
          schema.node("tableRow", rowAttrs, [
            schema.node("tableCell", null, [
              schema.node("paragraph", null, [
                schema.node("bookmarkBoundary", {
                  type: "start",
                  id: 7,
                  name: "boundary",
                }),
                schema.node("pageBreakRun"),
                schema.text("after"),
                schema.node("bookmarkBoundary", { type: "end", id: 7 }),
              ]),
            ]),
          ]),
        ]),
      ]);

      const table = toFlowBlocks(doc).at(0);
      if (table?.kind !== "table") {
        throw new Error("Expected table block");
      }

      const paragraph = table.rows.at(0)?.cells.at(0)?.blocks.at(0);
      expect(paragraph?.kind).toBe("paragraph");
      expect(
        paragraph?.kind === "paragraph"
          ? paragraph.runs.map((run) => run.kind)
          : [],
      ).toEqual(["text"]);
    },
  );

  test.each([
    { name: "ordinary", rowAttrs: null, cellAttrs: null, nested: false },
    {
      name: "cantSplit",
      rowAttrs: { _originalFormatting: { cantSplit: true } },
      cellAttrs: null,
      nested: false,
    },
    {
      name: "vMerge restart",
      rowAttrs: null,
      cellAttrs: { _vMergeRestart: true },
      nested: false,
    },
    { name: "nested table", rowAttrs: null, cellAttrs: null, nested: true },
    // An interior break needs table-fragment ownership, which cell-local flow
    // cannot model. The row is laid out whole rather than refused.
  ])("lays out a page-break run in a $name table-cell shape", (shape) => {
    const breakParagraph = schema.node("paragraph", null, [
      schema.text("A"),
      schema.node("pageBreakRun"),
      schema.text("B"),
    ]);
    const nestedContent = shape.nested
      ? [
          schema.node("table", null, [
            schema.node("tableRow", null, [
              schema.node("tableCell", null, [breakParagraph]),
            ]),
          ]),
          schema.node("paragraph"),
        ]
      : [breakParagraph];
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", shape.rowAttrs, [
          schema.node("tableCell", shape.cellAttrs, nestedContent),
        ]),
      ]),
    ]);
    const before = doc.toJSON();

    const table = toFlowBlocks(doc).at(0);
    expect(table?.kind).toBe("table");
    expect(doc.toJSON()).toEqual(before);
  });

  test("keeps explicit zero cell margins instead of restoring table defaults", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", { cellMargins: { left: 180, right: 180 } }, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { margins: { left: 0, right: 0 } }, [
            schema.node("paragraph"),
          ]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(table.rows.at(0)?.cells.at(0)?.padding).toMatchObject({
      left: 0,
      right: 0,
    });
  });

  test("preserves a zero-size styled cell border as a layout-free hairline", () => {
    const hairline = { style: "single", size: 0, color: { rgb: "000000" } };
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { borders: { top: hairline } }, [
            schema.node("paragraph", null, [schema.text("content")]),
          ]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(table.rows.at(0)?.cells.at(0)?.borders?.top).toMatchObject({
      width: 0,
      style: "solid",
    });
  });

  test("shows a merge a hidden row starts from the first shown row it covers", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", { hidden: true }, [
          schema.node("tableCell", null, [schema.node("paragraph")]),
          schema.node("tableCell", { rowspan: 2 }, [
            schema.node("paragraph", null, [schema.text("merged")]),
          ]),
        ]),
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [schema.node("paragraph")]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(table.rows.map(({ cells }) => cells.length)).toEqual([1, 2]);
    const shown = table.rows.at(1)?.cells.at(1);
    expect(shown?.rowSpan).toBeUndefined();
    expect(
      shown?.blocks.flatMap((block) =>
        block.kind === "paragraph"
          ? block.runs.flatMap((run) => (run.kind === "text" ? [run.text] : []))
          : [],
      ),
    ).toEqual(["merged"]);
  });

  test("carries cantSplit row formatting into layout blocks", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", { _originalFormatting: { cantSplit: true } }, [
          schema.node("tableCell", null, [schema.node("paragraph")]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(table.rows.at(0)?.cantSplit).toBe(true);
  });

  // Regression eigenpal #424 gap 14: the parser captured w:noWrap and the PM
  // schema carried it, but convertTableCell dropped the field, so cells like
  // case numbers / citations wrapped where Word kept them on one line.
  test("threads the cell noWrap attribute into the engine TableCell", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { noWrap: true }, [
            schema.node("paragraph", null, [schema.text("CASE 123-456")]),
          ]),
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("default")]),
          ]),
        ]),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const table = blocks.at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }
    const row = table.rows.at(0);
    if (!row) {
      throw new Error("Expected table row");
    }

    expect(row.cells.at(0)?.noWrap).toBe(true);
    expect(row.cells.at(1)?.noWrap).toBeUndefined();
  });

  test("keeps the line in an empty hidden-mark cell but collapses after content", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { hideMark: true }, [
            schema.node("paragraph"),
          ]),
          schema.node("tableCell", null, [schema.node("paragraph")]),
          schema.node("tableCell", { hideMark: true }, [
            schema.node("paragraph", null, [schema.text("content")]),
            schema.node("paragraph"),
          ]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }
    const hiddenMarkerParagraph = table.rows.at(0)?.cells.at(0)?.blocks.at(0);
    const ordinaryParagraph = table.rows.at(0)?.cells.at(1)?.blocks.at(0);
    const hiddenMarkerTerminator = table.rows.at(0)?.cells.at(2)?.blocks.at(1);

    expect(hiddenMarkerParagraph?.kind).toBe("paragraph");
    expect(ordinaryParagraph?.kind).toBe("paragraph");
    if (
      hiddenMarkerParagraph?.kind !== "paragraph" ||
      ordinaryParagraph?.kind !== "paragraph" ||
      hiddenMarkerTerminator?.kind !== "paragraph"
    ) {
      return;
    }
    expect(
      hiddenMarkerParagraph.attrs?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
    expect(hiddenMarkerTerminator?.attrs?.suppressEmptyParagraphHeight).toBe(
      true,
    );
    expect(
      ordinaryParagraph.attrs?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("collapses a sole hidden cell end mark after the table stops opening the story", () => {
    const table = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", { hideMark: true }, [
          schema.node("paragraph"),
        ]),
      ]),
    ]);
    const opening = schema.node("doc", null, [table]);
    const later = schema.node("doc", null, [
      schema.node("paragraph", null, [schema.text("Lead")]),
      table,
    ]);
    const paragraphBlocks = new ParagraphBlockCache();
    const terminalMark = (doc: typeof opening) => {
      const flow = toFlowBlocks(doc, { paragraphBlocks }).find(
        (block) => block.kind === "table",
      );
      const mark = flow?.rows.at(0)?.cells.at(0)?.blocks.at(0);
      if (mark?.kind !== "paragraph") {
        panic("Expected a cell end paragraph");
      }
      return mark.attrs?.suppressEmptyParagraphHeight ?? false;
    };

    expect([
      terminalMark(opening),
      terminalMark(later),
      terminalMark(opening),
    ]).toEqual([false, true, false]);
  });

  test("threads the cell text direction into the engine TableCell", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", { textDirection: "btLr" }, [
            schema.node("paragraph", null, [schema.text("Rotated cell")]),
          ]),
          schema.node("tableCell", null, [schema.node("paragraph")]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(table.rows.at(0)?.cells.at(0)?.textDirection).toBe("btLr");
    expect(table.rows.at(0)?.cells.at(1)?.textDirection).toBeUndefined();
  });

  test("keeps an authored trailing empty paragraph after prose cell content", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("content")]),
            schema.node("paragraph"),
          ]),
          schema.node("tableCell", null, [schema.node("paragraph")]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    const cells = table.rows.at(0)?.cells;
    expect(
      expectParagraphFlowBlock(cells?.at(0)?.blocks.at(-1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
    expect(
      expectParagraphFlowBlock(cells?.at(1)?.blocks.at(0)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("suppresses the required trailing paragraph after a nested table", () => {
    const nestedTable = schema.node("table", null, [
      schema.node("tableRow", null, [
        schema.node("tableCell", null, [
          schema.node("paragraph", null, [schema.text("nested")]),
        ]),
      ]),
    ]);
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            nestedTable,
            schema.node("paragraph"),
          ]),
        ]),
      ]),
    ]);

    const table = toFlowBlocks(doc).at(0);
    if (table?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(
      expectParagraphFlowBlock(table.rows.at(0)?.cells.at(0)?.blocks.at(-1))
        .attrs?.suppressEmptyParagraphHeight,
    ).toBe(true);
  });

  test("suppresses only the final empty body paragraph after a final table", () => {
    const doc = schema.node("doc", null, [
      schema.node("table", null, [
        schema.node("tableRow", null, [
          schema.node("tableCell", null, [
            schema.node("paragraph", null, [schema.text("content")]),
          ]),
        ]),
      ]),
      schema.node("paragraph", {
        tabs: [{ position: 360, alignment: "left" }],
      }),
      schema.node("paragraph", {
        _originalFormatting: { runProperties: { italic: true } },
      }),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.map((block) => block.kind)).toEqual([
      "table",
      "paragraph",
      "paragraph",
    ]);
    expect(
      blocks
        .slice(1)
        .map((block) =>
          block.kind === "paragraph"
            ? block.attrs?.suppressEmptyParagraphHeight
            : undefined,
        ),
    ).toEqual([undefined, true]);
  });

  test("suppresses a sole terminal empty body paragraph after a final table", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [schema.node("paragraph")]),
          ]),
        ]),
        schema.node("paragraph"),
      ]),
    );

    expect(
      expectParagraphFlowBlock(blocks.at(-1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBe(true);
  });

  test("keeps terminal empty paragraph height when the preceding block is prose", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("content")]),
        schema.node("paragraph"),
      ]),
    );

    expect(
      expectParagraphFlowBlock(blocks.at(-1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("keeps one line before the final marker in a repeated terminal empty run", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph", null, [schema.text("content")]),
        schema.node("paragraph"),
        schema.node("paragraph"),
      ]),
    );

    expect(
      blocks
        .slice(-2)
        .map((block) =>
          block.kind === "paragraph"
            ? block.attrs?.suppressEmptyParagraphHeight
            : undefined,
        ),
    ).toEqual([undefined, true]);
  });

  test("keeps terminal empty paragraph height when the document contains only empty paragraphs", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("paragraph"),
        schema.node("paragraph"),
      ]),
    );

    expect(
      blocks.map(
        (block) =>
          expectParagraphFlowBlock(block).attrs?.suppressEmptyParagraphHeight,
      ),
    ).toEqual([undefined, undefined]);
  });

  test("keeps a visible empty list item after a final table", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [schema.node("paragraph")]),
          ]),
        ]),
        schema.node("paragraph", {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarker: "1.",
        }),
      ]),
    );

    expect(
      expectParagraphFlowBlock(blocks.at(-1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });

  test("keeps empty paragraphs between a table and later body content", () => {
    const blocks = toFlowBlocks(
      schema.node("doc", null, [
        schema.node("table", null, [
          schema.node("tableRow", null, [
            schema.node("tableCell", null, [schema.node("paragraph")]),
          ]),
        ]),
        schema.node("paragraph"),
        schema.node("paragraph", null, [schema.text("later content")]),
      ]),
    );

    expect(
      expectParagraphFlowBlock(blocks.at(1)).attrs
        ?.suppressEmptyParagraphHeight,
    ).toBeUndefined();
  });
});

describe("toFlowBlocks list numbering", () => {
  test("normalizes Symbol-family bullet markers during flow conversion", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 8, ilvl: 0 },
          listIsBullet: true,
          listMarker: "\u00b7",
        },
        [schema.text("Bullet")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.at(0)?.kind).toBe("paragraph");
    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe(
      "\u2022",
    );
  });

  test("marks newly added numbering as a tracked insertion", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarker: "%1.",
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 12, author: "Reviewer", date: "2026-01-01" },
              previousFormatting: { numPr: null },
            },
          ],
        },
        [schema.text("Inserted list item")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarkerRevision,
    ).toEqual({
      kind: "ins",
      author: "Reviewer",
      date: "2026-01-01",
      revisionId: 12,
    });
  });

  test("renders removed numbering as a tracked deletion marker", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 13, author: "Reviewer", date: "2026-01-02" },
              previousFormatting: {
                numPr: { kind: "reference", numId: 1, ilvl: 0 },
                listIsBullet: false,
                listNumFmt: "decimal",
                listMarker: "%1.",
                listMarkerFormatting: {
                  fontFamily: {
                    cs: "Traditional Arabic",
                    csTheme: "majorBidi",
                  },
                },
              },
            },
          ],
        },
        [schema.text("Removed list item")],
      ),
    ]);

    const blocks = toFlowBlocks(doc, {
      theme: { fontScheme: { majorFont: { cs: "Sakkal Majalla" } } },
    });

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("1.");
    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarkerFormatting
        ?.complexScriptFontFamily,
    ).toBe("Sakkal Majalla");
    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarkerRevision,
    ).toEqual({
      kind: "del",
      author: "Reviewer",
      date: "2026-01-02",
      revisionId: 13,
    });
  });

  test("an inserted paragraph shows no marker for numbering it lost", () => {
    // A suggested paste split a numbered item: the new paragraph records the
    // item's numbering as removed, but had no number before the change. The
    // marker it would show is the same whether the change was just made (a
    // rendered label) or read back from the file (the level's template).
    for (const listMarker of ["2.", "%1."]) {
      const doc = schema.node("doc", null, [
        schema.node(
          "paragraph",
          {
            numPr: { kind: "reference", numId: 1, ilvl: 0 },
            listMarker: "1.",
            listNumFmt: "decimal",
            listIsBullet: false,
          },
          [schema.text("Numbered item")],
        ),
        schema.node(
          "paragraph",
          {
            pPrMark: {
              kind: "ins",
              info: { id: 20, author: "Reviewer", date: "2026-01-02" },
            },
            _propertyChanges: [
              {
                type: "paragraphPropertyChange",
                info: { id: 21, author: "Reviewer", date: "2026-01-02" },
                previousFormatting: {
                  numPr: { kind: "reference", numId: 1, ilvl: 0 },
                  listIsBullet: false,
                  listNumFmt: "decimal",
                  listMarker,
                  listMarkerTemplate: "%1.",
                },
              },
            ],
          },
          [schema.text("Pasted paragraph")],
        ),
      ]);

      const block = expectParagraphFlowBlock(toFlowBlocks(doc).at(1));

      expect(block.attrs?.listMarker).toBeUndefined();
      expect(block.attrs?.listMarkerRevision).toBeUndefined();
    }
  });

  test("styles a resolved removed-numbering marker as a tracked deletion", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 14, author: "Reviewer", date: "2026-01-03" },
              previousFormatting: {
                numPr: { kind: "reference", numId: 2, ilvl: 0 },
                listIsBullet: false,
                listNumFmt: "decimal",
              },
            },
          ],
        },
        [schema.text("Removed list item")],
      ),
    ]);

    const block = expectParagraphFlowBlock(toFlowBlocks(doc).at(0));

    expect(block.attrs?.listMarker).toBe("1.");
    expect(block.attrs?.listMarkerRevision).toEqual({
      kind: "del",
      author: "Reviewer",
      date: "2026-01-03",
      revisionId: 14,
    });
  });

  test("removed-numbering deletion numbers off the original stream", () => {
    // An inserted list item (numId 6) advances the final stream to (1). The
    // next item shares that numId but had its numbering removed; in the
    // pre-revision document the inserted item did not exist, so the deleted
    // marker restarts at 1 rather than continuing to 2 off the insertion.
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 6, ilvl: 0 },
          listMarker: "%1.",
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 21, author: "Reviewer", date: "2026-01-01" },
              previousFormatting: { numPr: null },
            },
          ],
        },
        [schema.text("Inserted list item")],
      ),
      schema.node(
        "paragraph",
        {
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 22, author: "Reviewer", date: "2026-01-02" },
              previousFormatting: {
                numPr: { kind: "reference", numId: 6, ilvl: 0 },
                listIsBullet: false,
                listNumFmt: "decimal",
                listMarker: "%1.",
              },
            },
          ],
        },
        [schema.text("Numbering removed")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);
    const inserted = blocks.at(0);
    const removed = blocks.at(1);
    if (inserted?.kind !== "paragraph" || removed?.kind !== "paragraph") {
      throw new Error("Expected paragraph blocks");
    }

    expect(inserted.attrs?.listMarkerRevision?.kind).toBe("ins");
    expect(removed.attrs?.listMarker).toBe("1.");
    expect(removed.attrs?.listMarkerRevision?.kind).toBe("del");
  });

  test("consecutive removed-numbering deletions advance the original stream", () => {
    // Two adjacent items (numId 6) whose numbering was removed keep their
    // original 1, 2 ordering: the deletion stream advances between them.
    const removedItem = (id: number, text: string) =>
      schema.node(
        "paragraph",
        {
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id, author: "Reviewer", date: "2026-01-02" },
              previousFormatting: {
                numPr: { kind: "reference", numId: 6, ilvl: 0 },
                listIsBullet: false,
                listNumFmt: "decimal",
                listMarker: "%1.",
              },
            },
          ],
        },
        [schema.text(text)],
      );
    const doc = schema.node("doc", null, [
      removedItem(31, "first"),
      removedItem(32, "second"),
    ]);

    const blocks = toFlowBlocks(doc);
    const first = blocks.at(0);
    const second = blocks.at(1);
    if (first?.kind !== "paragraph" || second?.kind !== "paragraph") {
      throw new Error("Expected paragraph blocks");
    }

    expect(first.attrs?.listMarker).toBe("1.");
    expect(second.attrs?.listMarker).toBe("2.");
  });

  test("changed numbering advances the original stream for the previous numId", () => {
    // Item 2's numbering changed from numId 7 to 8 (tracked) — shown as an
    // insertion of the new numId, but in the original document it sat under
    // numId 7. A later numId-7 deletion must continue from that consumed
    // count: a=1, [7->8 changed], deleted=3 — not 2.
    const renumbered = {
      type: "paragraphPropertyChange",
      info: { id: 41, author: "Reviewer", date: "2026-01-01" },
      previousFormatting: {
        numPr: { kind: "reference", numId: 7, ilvl: 0 },
        listIsBullet: false,
        listNumFmt: "decimal",
        listMarker: "%1.",
      },
    };
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { numPr: { kind: "reference", numId: 7, ilvl: 0 }, listMarker: "%1." },
        [schema.text("a")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 8, ilvl: 0 },
          listMarker: "%1.",
          _propertyChanges: [renumbered],
        },
        [schema.text("renumbered")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 7, ilvl: 0 },
          listMarker: "%1.",
          pPrMark: {
            kind: "del",
            info: { id: 42, author: "Reviewer", date: "2026-01-02" },
          },
        },
        [schema.text("deleted")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);
    const deleted = blocks.at(2);
    if (deleted?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(deleted.attrs?.listMarker).toBe("3.");
    expect(deleted.attrs?.listMarkerRevision?.kind).toBe("del");
  });

  test("marks changed numbering as a tracked insertion marker", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listIsBullet: true,
          listMarker: "\u00b7",
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 14, author: "Reviewer", date: "2026-01-03" },
              previousFormatting: {
                numPr: { kind: "reference", numId: 2, ilvl: 0 },
                listIsBullet: false,
                listNumFmt: "decimal",
                listMarker: "%1.",
              },
            },
          ],
        },
        [schema.text("Changed list item")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe(
      "\u2022",
    );
    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarkerRevision,
    ).toEqual({
      kind: "ins",
      author: "Reviewer",
      date: "2026-01-03",
      revisionId: 14,
    });
  });

  test("does not mark unrelated paragraph property changes as list insertions", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarker: "%1.",
          _propertyChanges: [
            {
              type: "paragraphPropertyChange",
              info: { id: 12, author: "Reviewer", date: "2026-01-01" },
              previousFormatting: { alignment: "left" },
            },
          ],
        },
        [schema.text("Plain list item")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(
      expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarkerRevision,
    ).toBeUndefined();
  });

  test("formats numbered markers using the paragraph number format", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarker: "%1.",
          listNumFmt: "upperRoman",
        },
        [schema.text("First")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 1, ilvl: 0 },
          listMarker: "%1.",
          listNumFmt: "upperRoman",
        },
        [schema.text("Second")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(blocks.at(0)?.kind).toBe("paragraph");
    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("I.");
    expect(blocks.at(1)?.kind).toBe("paragraph");
    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.listMarker).toBe(
      "II.",
    );
  });

  test("renders repeated placeholders and repeated-letter counters after z", () => {
    const paragraphs = Array.from({ length: 28 }, (_unused, index) =>
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 9, ilvl: 0 },
          listMarker: "%1.%1",
          listNumFmt: "lowerLetter",
          listLevelNumFmts: ["lowerLetter"],
        },
        [schema.text(`Item ${index + 1}`)],
      ),
    );

    const blocks = toFlowBlocks(schema.node("doc", null, paragraphs));

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe(
      "a.a",
    );
    expect(expectParagraphFlowBlock(blocks.at(25)).attrs?.listMarker).toBe(
      "z.z",
    );
    expect(expectParagraphFlowBlock(blocks.at(26)).attrs?.listMarker).toBe(
      "aa.aa",
    );
    expect(expectParagraphFlowBlock(blocks.at(27)).attrs?.listMarker).toBe(
      "bb.bb",
    );
  });

  test("formats each level in a multi-level marker with its own number format", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 3, ilvl: 0 },
          listMarker: "%1.",
          listNumFmt: "upperRoman",
          listLevelNumFmts: ["upperRoman"],
        },
        [schema.text("Parent")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 3, ilvl: 1 },
          listMarker: "%1.%2)",
          listNumFmt: "lowerLetter",
          listLevelNumFmts: ["upperRoman", "lowerLetter"],
        },
        [schema.text("Child")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("I.");
    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.listMarker).toBe(
      "I.a)",
    );
  });

  test("restarts a child counter after returning to its parent level", () => {
    const paragraph = (level: number, text: string) =>
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 3, ilvl: level },
          listNumFmt: "decimal",
          listMarkerTemplate: level === 0 ? "%1." : "%1.%2.",
        },
        [schema.text(text)],
      );
    const doc = schema.node("doc", null, [
      paragraph(0, "First parent"),
      paragraph(1, "First child"),
      paragraph(0, "Second parent"),
      paragraph(1, "Second child"),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(
      blocks.map((block) => expectParagraphFlowBlock(block).attrs?.listMarker),
    ).toEqual(["1.", "1.1.", "2.", "2.1."]);
  });

  test("never emits a non-finite list marker", () => {
    const nonFiniteCounters = [
      Number.NaN,
      Number.POSITIVE_INFINITY,
      Number.NEGATIVE_INFINITY,
    ];
    const doc = schema.node(
      "doc",
      null,
      nonFiniteCounters.map((listStartOverride, index) =>
        schema.node(
          "paragraph",
          {
            numPr: { kind: "reference", numId: index + 10, ilvl: 0 },
            listNumFmt: "decimal",
            listMarkerTemplate: "%1.",
            listLevelStarts: [4],
            listStartOverride,
          },
          [schema.text(`Item ${index + 1}`)],
        ),
      ),
    );

    const markers = toFlowBlocks(doc).map(
      (block) => expectParagraphFlowBlock(block).attrs?.listMarker,
    );

    expect(markers).toEqual(["4.", "4.", "4."]);
    expect(markers.every((marker) => !/NaN|Infinity/.test(marker ?? ""))).toBe(
      true,
    );
  });

  test("uses authored starts when a nested list begins without parent paragraphs", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 8, ilvl: 1 },
          listMarker: "%1.%2.",
          listNumFmt: "decimal",
          listLevelNumFmts: ["decimal", "decimal"],
          listLevelStarts: [3, 3],
        },
        [schema.text("First visible child")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 8, ilvl: 1 },
          listMarker: "%1.%2.",
          listNumFmt: "decimal",
          listLevelNumFmts: ["decimal", "decimal"],
          listLevelStarts: [3, 3],
        },
        [schema.text("Second visible child")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe(
      "3.3.",
    );
    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.listMarker).toBe(
      "3.4.",
    );
  });

  test("advances nested lists whose authored start is zero", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 4, ilvl: 1 },
          listMarker: "%1.%2.",
          listNumFmt: "decimal",
          listLevelStarts: [0, 0],
          listLevelNumFmts: ["decimal", "decimal"],
        },
        [schema.text("First")],
      ),
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 4, ilvl: 1 },
          listMarker: "%1.%2.",
          listNumFmt: "decimal",
          listLevelStarts: [0, 0],
          listLevelNumFmts: ["decimal", "decimal"],
        },
        [schema.text("Second")],
      ),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe(
      "0.0.",
    );
    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.listMarker).toBe(
      "0.1.",
    );
  });

  test("formats legal multilevel markers with decimal parent placeholders", () => {
    const paragraphs = [];
    for (let index = 1; index <= 7; index += 1) {
      paragraphs.push(
        schema.node(
          "paragraph",
          {
            numPr: { kind: "reference", numId: 7, ilvl: 0 },
            listMarker: "%1",
            listNumFmt: "lowerLetter",
            listLevelNumFmts: ["lowerLetter"],
          },
          [schema.text(`Level ${index}`)],
        ),
      );
    }
    for (let index = 1; index <= 5; index += 1) {
      paragraphs.push(
        schema.node(
          "paragraph",
          {
            numPr: { kind: "reference", numId: 7, ilvl: 1 },
            listMarker: "%1.%2",
            listNumFmt: "lowerLetter",
            listLevelNumFmts: ["lowerLetter", "lowerLetter"],
          },
          [schema.text(`Level 7.${index}`)],
        ),
      );
    }
    paragraphs.push(
      schema.node(
        "paragraph",
        {
          numPr: { kind: "reference", numId: 7, ilvl: 2 },
          listIsLegal: true,
          listMarker: "%1.%2.%3",
          listNumFmt: "decimal",
          listLevelNumFmts: ["lowerLetter", "lowerLetter", "decimal"],
        },
        [schema.text("Level 7.5.1")],
      ),
    );

    const blocks = toFlowBlocks(schema.node("doc", null, paragraphs));

    expect(expectParagraphFlowBlock(blocks.at(-1)).attrs?.listMarker).toBe(
      "7.5.1",
    );
  });

  test("continues numbering inside text boxes", () => {
    const textBoxNode = schema.nodes["textBox"];
    if (!textBoxNode) {
      throw new Error("Expected textBox node in schema");
    }

    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { numPr: { kind: "reference", numId: 4, ilvl: 0 }, listMarker: "%1." },
        [schema.text("Before")],
      ),
      textBoxNode.create(null, [
        schema.node(
          "paragraph",
          {
            numPr: { kind: "reference", numId: 4, ilvl: 0 },
            listMarker: "%1.",
          },
          [schema.text("Inside")],
        ),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const textBox = blocks.at(1);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("1.");
    expect(textBox?.kind).toBe("textBox");
    if (textBox?.kind !== "textBox") {
      throw new Error("Expected textBox block");
    }
    const contentBlock = textBox.content.at(0);
    expect(contentBlock?.kind).toBe("paragraph");
    if (contentBlock?.kind !== "paragraph") {
      throw new Error("Expected paragraph in text box");
    }
    expect(contentBlock.attrs?.listMarker).toBe("2.");
  });

  test("carries anchored text-box position into flow blocks", () => {
    const textBoxNode = schema.nodes["textBox"];
    if (!textBoxNode) {
      throw new Error("Expected textBox node in schema");
    }

    const position = {
      horizontal: { relativeTo: "margin", align: "center" },
      vertical: { relativeTo: "page", posOffset: 123_456 },
    } as const;
    const doc = schema.node("doc", null, [
      textBoxNode.create(
        {
          wrapType: "topAndBottom",
          position,
        },
        [schema.node("paragraph", null, [schema.text("Inside")])],
      ),
    ]);

    const textBox = toFlowBlocks(doc).at(0);

    expect(textBox?.kind).toBe("textBox");
    if (textBox?.kind !== "textBox") {
      throw new Error("Expected textBox block");
    }
    expect(textBox.wrapType).toBe("topAndBottom");
    expect(textBox.position).toEqual(position);
  });

  test("substitutes style-inherited marker templates without paragraph numPr", () => {
    const doc = schema.node("doc", null, [
      schema.node(
        "paragraph",
        { numPr: { kind: "reference", numId: 5, ilvl: 0 }, listMarker: "%1." },
        [schema.text("Numbered")],
      ),
      schema.node("paragraph", { listMarker: "%1." }, [
        schema.text("Style inherited"),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);

    expect(expectParagraphFlowBlock(blocks.at(0)).attrs?.listMarker).toBe("1.");
    expect(expectParagraphFlowBlock(blocks.at(1)).attrs?.listMarker).toBe("1.");
  });
});

// Regression guard for the eigenpal #424 opacity render pipeline. PR #517
// review (gemini-code-assist) flagged that `attrs.opacity !== undefined` in
// buildImageRun allowed the PM schema's null default to leak into
// ImageRun.opacity (typed `number | undefined`). Inline image attributes also
// carry rounded OOXML dimensions, where zero is a valid subpixel result rather
// than an absent value that should receive the default size.
describe("toFlowBlocks image attribute normalization", () => {
  const paintableImageSource = "data:image/png;base64,";

  test.each(["", "  ", "https://example.invalid/image.png"])(
    "omits inline image nodes with rejected source %j",
    (src) => {
      const doc = schema.node("doc", null, [
        schema.node("paragraph", null, [
          requireNodeType(schema, "image").create({
            src,
            width: 100,
            height: 100,
          }),
        ]),
      ]);

      const paragraph = toFlowBlocks(doc).at(0);

      expect(paragraph?.kind).toBe("paragraph");
      if (paragraph?.kind === "paragraph") {
        expect(paragraph.runs).toEqual([]);
      }
    },
  );

  test.each(["  ", "https://example.invalid/image.png"])(
    "omits standalone image nodes with rejected source %j",
    (src) => {
      const image = requireNodeType(schema, "image").create({ src });
      const doc = schema.topNodeType.create(null, [image]);

      expect(toFlowBlocks(doc)).toEqual([]);
    },
  );

  test("preserves zero-sized inline image dimensions", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 1,
          height: 0,
        }),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const imageRun = paragraph.runs.find((run) => run.kind === "image");

    expect(imageRun?.height).toBe(0);
  });

  test("preserves zero-sized standalone image dimensions", () => {
    const image = requireNodeType(schema, "image").create({
      src: paintableImageSource,
      width: 1,
      height: 0,
    });
    // The schema currently declares images inline-only, but the layout bridge
    // retains a standalone-image conversion path for structural callers.
    const doc = schema.topNodeType.create(null, [image]);

    const block = toFlowBlocks(doc).at(0);

    expect(block?.kind).toBe("image");
    if (block?.kind === "image") {
      expect(block.height).toBe(0);
    }
  });

  test("drops PM null default for inline image opacity (ImageRun)", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 100,
          height: 100,
        }),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const imageRun = paragraph.runs.find((run) => run.kind === "image");
    if (imageRun?.kind !== "image") {
      throw new Error("Expected image run");
    }
    // Critical: must be `undefined`, not `null`. The PM schema default is
    // `null` and the bridge must filter it so downstream consumers (the
    // painter, the floating-image collector) see only valid numbers.
    expect(imageRun.opacity).toBeUndefined();
    expect(imageRun.brightness).toBeUndefined();
    expect(imageRun.contrast).toBeUndefined();
  });

  test("preserves explicit inline image visual effects", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 100,
          height: 100,
          opacity: 0.5,
          brightness: 70.001,
          contrast: -70,
        }),
      ]),
    ]);

    const blocks = toFlowBlocks(doc);
    const paragraph = blocks.at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const imageRun = paragraph.runs.find((run) => run.kind === "image");
    if (imageRun?.kind !== "image") {
      throw new Error("Expected image run");
    }
    expect(imageRun.opacity).toBe(0.5);
    expect(imageRun.brightness).toBe(70.001);
    expect(imageRun.contrast).toBe(-70);
  });

  test("preserves authored table-cell anchor scope on image runs", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 100,
          height: 100,
          wrapType: "square",
          displayMode: "float",
          anchor: { layoutInCell: false },
        }),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const imageRun = paragraph.runs.find((run) => run.kind === "image");

    expect(imageRun?.layoutInCell).toBe(false);
  });

  test("forces table-cell anchor scope when the document's compatibility mode requires it", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 100,
          height: 100,
          wrapType: "square",
          displayMode: "float",
          anchor: { layoutInCell: false },
        }),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc, { forceAnchorLayoutInCell: true }).at(
      0,
    );
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }
    const imageRun = paragraph.runs.find((run) => run.kind === "image");

    expect(imageRun?.layoutInCell).toBe(true);
  });

  test("marks embedded-object previews for exact line-height measurement", () => {
    const doc = schema.node("doc", null, [
      schema.node("paragraph", null, [
        requireNodeType(schema, "image").create({
          src: paintableImageSource,
          width: 20,
          height: 18,
          _docxObjectPreview: true,
        }),
      ]),
    ]);

    const paragraph = toFlowBlocks(doc).at(0);
    if (paragraph?.kind !== "paragraph") {
      throw new Error("Expected paragraph block");
    }

    expect(paragraph.runs.at(0)).toMatchObject({
      kind: "image",
      exactLineHeight: true,
    });
  });
});

test("font resolution stays owned by each derived document without changing authored data", () => {
  const doc = schema.node("doc", null, [
    schema.node("paragraph", null, [
      schema.text("same text", [
        schema.mark("fontFamily", { value: "Calibri" }),
      ]),
    ]),
  ]);
  const before = doc.toJSON();
  const firstMap = new Map([["Calibri", "folio-embedded-first-Calibri"]]);
  const secondMap = new Map([["Calibri", "folio-embedded-second-Calibri"]]);
  const first = toFlowBlocks(doc, { embeddedFontFamilyMap: firstMap }).at(0);
  const second = toFlowBlocks(doc, { embeddedFontFamilyMap: secondMap }).at(0);
  if (first?.kind !== "paragraph" || second?.kind !== "paragraph")
    return panic("Expected paragraphs");
  const firstRun = first.runs.at(0);
  const secondRun = second.runs.at(0);
  if (firstRun?.kind !== "text" || secondRun?.kind !== "text")
    return panic("Expected text runs");
  expect(buildFontString(buildRunFontStyle(firstRun, "Calibri", 11))).toContain(
    "folio-embedded-first-Calibri",
  );
  expect(
    buildFontString(buildRunFontStyle(secondRun, "Calibri", 11)),
  ).toContain("folio-embedded-second-Calibri");
  expect(buildFontString(buildRunFontStyle(firstRun, "Calibri", 11))).toContain(
    "folio-embedded-first-Calibri",
  );
  expect(hashParagraphBlock(first)).not.toBe(hashParagraphBlock(second));
  expect(doc.toJSON()).toEqual(before);
});
