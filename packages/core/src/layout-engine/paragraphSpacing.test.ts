import { describe, expect, test } from "bun:test";

import { expectParagraphFlowBlock } from "../../../../test/paragraphBlock";
import { withFakeTextMeasure } from "./measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "./measure/measureBlocks";
import { NO_FIELD_VALUES } from "./measure/measureParagraph";
import {
  resolveEffectiveParagraphSpacing,
  resolveEffectiveParagraphSpacingTree,
  resolveParagraphGap,
} from "./paragraphSpacing";
import type {
  ParagraphAttrs,
  ParagraphBlock,
  TableBlock,
  TextBoxBlock,
} from "./types";

const paragraph = (
  id: string,
  attrs: ParagraphAttrs,
  text = id,
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
  attrs,
});

describe("resolveEffectiveParagraphSpacing", () => {
  test("collapses only inherited spacing on an otherwise bare empty paragraph", () => {
    const inherited = paragraph(
      "inherited",
      { spacing: { before: 12, after: 18 } },
      "",
    );
    const explicit = paragraph(
      "explicit",
      {
        spacing: { before: 12, after: 18 },
        spacingExplicit: { before: true },
      },
      "",
    );

    expect(resolveEffectiveParagraphSpacing(inherited)).toEqual({
      before: 0,
      after: 0,
    });
    expect(resolveEffectiveParagraphSpacing(explicit)).toEqual({
      before: 12,
      after: 0,
    });
  });

  test("preserves inherited spacing when the empty paragraph has authored provenance", () => {
    expect(
      resolveEffectiveParagraphSpacing(
        paragraph(
          "styled",
          { styleId: "Body", spacing: { before: 12, after: 18 } },
          "",
        ),
      ),
    ).toEqual({ before: 12, after: 18 });
  });
});

describe("resolveEffectiveParagraphSpacingTree", () => {
  test("derives contextual spacing without mutating authored paragraphs", () => {
    const first = paragraph("first", {
      styleId: "Body",
      contextualSpacing: true,
      spacing: { before: 5, after: 13 },
    });
    const second = paragraph("second", {
      styleId: "Body",
      contextualSpacing: true,
      spacing: { before: 5, after: 13 },
    });

    const resolved = resolveEffectiveParagraphSpacingTree([first, second]);

    expect(first.attrs?.spacing).toEqual({ before: 5, after: 13 });
    expect(second.attrs?.spacing).toEqual({ before: 5, after: 13 });
    expect(
      resolved.map((block) => expectParagraphFlowBlock(block).attrs?.spacing),
    ).toEqual([
      { before: 5, after: 0 },
      { before: 0, after: 13 },
    ]);
    const repeated = resolveEffectiveParagraphSpacingTree(resolved);
    expect(repeated).toBe(resolved);
    expect(repeated.at(0)).toBe(resolved.at(0));
    expect(repeated.at(1)).toBe(resolved.at(1));
  });

  test("only continuous section markers preserve contextual style adjacency", () => {
    const attrs = {
      styleId: "Body",
      contextualSpacing: true,
      spacing: { before: 12, after: 18 },
    };
    const first = paragraph("first", attrs);
    for (const styleId of ["Body", "Heading"]) {
      const second = paragraph("second", { ...attrs, styleId });
      for (const type of [
        "continuous",
        "nextPage",
        "nextColumn",
        "evenPage",
        "oddPage",
      ] as const) {
        const boundary = { kind: "sectionBreak", id: "section", type } as const;
        const flow = resolveEffectiveParagraphSpacingTree([
          first,
          boundary,
          second,
        ]);
        const suppress = styleId === "Body" && type === "continuous";
        expect(expectParagraphFlowBlock(flow.at(0)).attrs?.spacing?.after).toBe(
          suppress ? 0 : 18,
        );
        expect(
          expectParagraphFlowBlock(flow.at(2)).attrs?.spacing?.before,
        ).toBe(suppress ? 0 : 12);
        expect(Object.is(flow.at(1), boundary)).toBe(true);
        expect(resolveEffectiveParagraphSpacingTree(flow)).toBe(flow);
      }
    }
    expect(first.attrs?.spacing).toEqual({ before: 12, after: 18 });
  });

  test("a continuous section does not join separate list sequences or cross a break", () => {
    const list = {
      listNumbering: { numId: 7, ilvl: 0 },
      automaticSpacing: { before: true, after: true },
      spacing: { before: 12, after: 18 },
    };
    const section = {
      kind: "sectionBreak",
      id: "s",
      type: "continuous",
    } as const;
    const one = paragraph("one", list);
    const two = paragraph("two", list);
    const sequence = [one, section, two];
    expect(
      Object.is(resolveEffectiveParagraphSpacingTree(sequence), sequence),
    ).toBe(true);
    const body = paragraph("lead", {
      contextualSpacing: true,
      spacing: list.spacing,
    });
    const page = { kind: "pageBreak", id: "page" } as const;
    const separated = [body, section, page, two];
    expect(
      Object.is(resolveEffectiveParagraphSpacingTree(separated), separated),
    ).toBe(true);
  });

  test("suppresses automatic spacing only inside one numbered sequence", () => {
    const first = paragraph("first", {
      automaticSpacing: { after: true },
      listNumbering: { numId: 4, ilvl: 0 },
      spacing: { before: 18, after: 18 },
    });
    const second = paragraph("second", {
      automaticSpacing: { before: true },
      listNumbering: { numId: 4, ilvl: 0 },
      spacing: { before: 18, after: 18 },
    });
    const boundary = paragraph("boundary", {
      automaticSpacing: { before: true },
      listNumbering: { numId: 5, ilvl: 0 },
      spacing: { before: 18, after: 18 },
    });

    const resolved = resolveEffectiveParagraphSpacingTree([
      first,
      second,
      boundary,
    ]);

    expect(
      resolved.map((block) => expectParagraphFlowBlock(block).attrs?.spacing),
    ).toEqual([
      { before: 18, after: 0 },
      { before: 0, after: 18 },
      { before: 18, after: 18 },
    ]);
  });

  test.each([
    ["Cell", 0, 0],
    ["Other", 8, 6],
  ] as const)(
    "resolves contextual spacing at the edge of the adjacent %s cell",
    (rightStyle, leftAfter, rightBefore) => {
      const left = paragraph("left", {
        styleId: "Cell",
        contextualSpacing: true,
        spacing: { after: 8 },
      });
      const right = paragraph("right", {
        styleId: rightStyle,
        contextualSpacing: true,
        spacing: { before: 6 },
      });
      const table: TableBlock = {
        kind: "table",
        id: "table",
        rows: [
          {
            id: "row",
            cells: [
              { id: "left-cell", blocks: [left] },
              { id: "right-cell", blocks: [right] },
            ],
          },
        ],
      };

      const resolved = resolveEffectiveParagraphSpacingTree([table]).at(0);
      if (resolved?.kind !== "table") {
        throw new Error("Expected table block");
      }

      expect(
        resolved.rows.at(0)?.cells.map((cell) => {
          const block = cell.blocks.at(0);
          return block?.kind === "paragraph" ? block.attrs?.spacing : undefined;
        }),
      ).toEqual([{ after: leftAfter }, { before: rightBefore }]);
      expect(left.attrs?.spacing).toEqual({ after: 8 });
      expect(right.attrs?.spacing).toEqual({ before: 6 });
      expect(resolveEffectiveParagraphSpacingTree([resolved]).at(0)).toBe(
        resolved,
      );
    },
  );

  test("keeps spacing between cells separated by a vertical merge", () => {
    const left = paragraph("left", {
      styleId: "Cell",
      contextualSpacing: true,
      spacing: { after: 8 },
    });
    const right = paragraph("right", {
      styleId: "Cell",
      contextualSpacing: true,
      spacing: { before: 6 },
    });
    const table: TableBlock = {
      kind: "table",
      id: "table",
      columnWidths: [60, 60, 60],
      rows: [
        {
          id: "first-row",
          cells: [
            { id: "first-left", blocks: [] },
            { id: "merged", rowSpan: 2, blocks: [] },
            { id: "first-right", blocks: [] },
          ],
        },
        {
          id: "second-row",
          cells: [
            { id: "left-cell", blocks: [left] },
            { id: "right-cell", blocks: [right] },
          ],
        },
      ],
    };

    const resolved = resolveEffectiveParagraphSpacingTree([table]).at(0);

    expect(resolved === table).toBe(true);
    expect(left.attrs?.spacing?.after).toBe(8);
    expect(right.attrs?.spacing?.before).toBe(6);
  });

  test("compares a row's edge paragraphs with its row end mark in the default style", () => {
    const edge = (id: string, styleId?: string) =>
      paragraph(id, {
        ...(styleId === undefined ? {} : { styleId }),
        contextualSpacing: true,
        spacing: { before: 6, after: 8 },
      });
    const table: TableBlock = {
      kind: "table",
      id: "table",
      rows: [
        {
          id: "first-row",
          cells: [
            { id: "a", blocks: [edge("a")] },
            { id: "b", blocks: [edge("b")] },
          ],
        },
        {
          id: "second-row",
          cells: [
            { id: "c", blocks: [edge("c")] },
            { id: "d", blocks: [edge("d", "Cell")] },
          ],
        },
      ],
    };

    const resolved = resolveEffectiveParagraphSpacingTree([table]).at(0);
    if (resolved?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(
      resolved.rows.map((row) =>
        row.cells.map((cell) => {
          const block = cell.blocks.at(0);
          return block?.kind === "paragraph" ? block.attrs?.spacing : undefined;
        }),
      ),
    ).toEqual([
      // No body paragraph leads the table, so its first paragraph keeps its
      // space before; the first row's last cell meets its row end mark.
      [
        { before: 6, after: 0 },
        { before: 0, after: 0 },
      ],
      // The row above ends in a default-style mark; a styled paragraph
      // matches neither its unstyled neighbour nor the row end mark.
      [
        { before: 0, after: 8 },
        { before: 6, after: 8 },
      ],
    ]);
    expect(resolveEffectiveParagraphSpacingTree([resolved]).at(0)).toBe(
      resolved,
    );
  });

  test("keeps spacing beside a cell merged down from the row above", () => {
    const unstyled = (id: string) =>
      paragraph(id, {
        contextualSpacing: true,
        spacing: { before: 6, after: 8 },
      });
    const opening = unstyled("opening");
    const closing = unstyled("closing");
    const table: TableBlock = {
      kind: "table",
      id: "table",
      columnWidths: [60, 60, 60],
      rows: [
        {
          id: "first-row",
          cells: [
            { id: "merged-start", rowSpan: 2, blocks: [] },
            { id: "middle", blocks: [] },
            { id: "merged-end", rowSpan: 2, blocks: [] },
          ],
        },
        {
          id: "second-row",
          cells: [{ id: "only", blocks: [opening, closing] }],
        },
      ],
    };

    const resolved = resolveEffectiveParagraphSpacingTree([table]).at(0);
    if (resolved?.kind !== "table") {
      throw new Error("Expected table block");
    }

    expect(
      resolved.rows
        .at(1)
        ?.cells.at(0)
        ?.blocks.map((block) =>
          block.kind === "paragraph" ? block.attrs?.spacing : undefined,
        ),
    ).toEqual([
      { before: 6, after: 0 },
      { before: 0, after: 8 },
    ]);
  });

  test("resolves a table's leading contextual spacing against the current lead style", () => {
    withFakeTextMeasure(() => {
      const first = paragraph("first", {
        styleId: "A",
        contextualSpacing: true,
        spacing: { before: 6 },
      });
      const table: TableBlock = {
        kind: "table",
        id: "table",
        rows: [{ id: "row", cells: [{ id: "cell", blocks: [first] }] }],
      };

      const layoutWithLeadStyle = (styleId: string) => {
        const lead = paragraph("lead", {
          styleId,
          contextualSpacing: true,
          spacing: { after: 7 },
        });
        const blocks = resolveEffectiveParagraphSpacingTree([lead, table]);
        const [resolvedLead, resolvedTable] = blocks;
        if (
          resolvedLead?.kind !== "paragraph" ||
          resolvedTable?.kind !== "table"
        ) {
          throw new Error("Expected lead paragraph and table");
        }
        const cellStart = resolvedTable.rows.at(0)?.cells.at(0)?.blocks.at(0);
        const measure = measureBlocks(blocks, 220, NO_FIELD_VALUES).at(1);
        if (cellStart?.kind !== "paragraph" || measure?.kind !== "table") {
          throw new Error("Expected a measured table with a cell paragraph");
        }
        expect(resolvedLead.attrs?.spacing?.after).toBe(7);
        return {
          before: cellStart.attrs?.spacing?.before,
          height: measure.totalHeight,
        };
      };

      const firstMatch = layoutWithLeadStyle("A");
      const different = layoutWithLeadStyle("B");
      const secondMatch = layoutWithLeadStyle("A");

      expect([firstMatch.before, different.before, secondMatch.before]).toEqual(
        [0, 6, 0],
      );
      expect(different.height - firstMatch.height).toBeCloseTo(6);
      expect(secondMatch.height).toBe(firstMatch.height);
      expect(first.attrs?.spacing?.before).toBe(6);
    });
  });

  test("opens a nested table's first row after a row end mark", () => {
    const opening = (styleId?: string) =>
      paragraph("opening", {
        ...(styleId === undefined ? {} : { styleId }),
        contextualSpacing: true,
        spacing: { before: 6 },
      });
    const tableWith = (first: ParagraphBlock): TableBlock => ({
      kind: "table",
      id: "inner",
      rows: [
        { id: "inner-row", cells: [{ id: "inner-cell", blocks: [first] }] },
      ],
    });
    const outerWith = (inner: TableBlock): TableBlock => ({
      kind: "table",
      id: "outer",
      rows: [
        { id: "outer-row", cells: [{ id: "outer-cell", blocks: [inner] }] },
      ],
    });
    const nestedOpeningBefore = (inner: TableBlock) => {
      const outer = resolveEffectiveParagraphSpacingTree([outerWith(inner)]).at(
        0,
      );
      const nested =
        outer?.kind === "table"
          ? outer.rows.at(0)?.cells.at(0)?.blocks.at(0)
          : undefined;
      const first =
        nested?.kind === "table"
          ? nested.rows.at(0)?.cells.at(0)?.blocks.at(0)
          : undefined;
      return first?.kind === "paragraph" ? first.attrs?.spacing?.before : -1;
    };

    // The row end mark is in the default style: an unstyled paragraph matches it.
    expect(nestedOpeningBefore(tableWith(opening()))).toBe(0);
    expect(nestedOpeningBefore(tableWith(opening("Cell")))).toBe(6);
    // A body table with no paragraph before it meets nothing.
    const body = resolveEffectiveParagraphSpacingTree([
      tableWith(opening()),
    ]).at(0);
    const bodyFirst =
      body?.kind === "table"
        ? body.rows.at(0)?.cells.at(0)?.blocks.at(0)
        : undefined;
    expect(
      bodyFirst?.kind === "paragraph" ? bodyFirst.attrs?.spacing?.before : -1,
    ).toBe(6);
  });

  test("measures a nested table with its first row after a row end mark", () => {
    withFakeTextMeasure(() => {
      const outerHeight = (contextualSpacing: boolean) => {
        const first = paragraph("opening", {
          contextualSpacing,
          spacing: { before: 6 },
        });
        const inner: TableBlock = {
          kind: "table",
          id: `inner-${String(contextualSpacing)}`,
          rows: [
            { id: "inner-row", cells: [{ id: "inner-cell", blocks: [first] }] },
          ],
        };
        const outer: TableBlock = {
          kind: "table",
          id: `outer-${String(contextualSpacing)}`,
          rows: [
            { id: "outer-row", cells: [{ id: "outer-cell", blocks: [inner] }] },
          ],
        };
        const measure = measureBlocks(
          resolveEffectiveParagraphSpacingTree([outer]),
          220,
          NO_FIELD_VALUES,
        ).at(0);
        if (measure?.kind !== "table") {
          throw new Error("Expected a measured table");
        }
        return measure.totalHeight;
      };

      expect(outerHeight(false) - outerHeight(true)).toBeCloseTo(6);
    });
  });

  test("resolves nested table and text-box stories with structural sharing", () => {
    const tableFirst = paragraph("table-first", {
      styleId: "Cell",
      contextualSpacing: true,
      spacing: { after: 8 },
    });
    const tableSecond = paragraph("table-second", {
      styleId: "Cell",
      contextualSpacing: true,
      spacing: { before: 6 },
    });
    const table: TableBlock = {
      kind: "table",
      id: "table",
      rows: [
        {
          id: "row",
          cells: [{ id: "cell", blocks: [tableFirst, tableSecond] }],
        },
      ],
    };
    const textBoxFirst = paragraph("box-first", {
      styleId: "Box",
      contextualSpacing: true,
      spacing: { after: 9 },
    });
    const textBoxSecond = paragraph("box-second", {
      styleId: "Box",
      contextualSpacing: true,
      spacing: { before: 7 },
    });
    const textBox: TextBoxBlock = {
      kind: "textBox",
      id: "box",
      width: 200,
      content: [textBoxFirst, textBoxSecond],
    };
    const unchanged = paragraph("unchanged", { spacing: { after: 4 } });

    const resolved = resolveEffectiveParagraphSpacingTree([
      table,
      textBox,
      unchanged,
    ]);

    expect(resolved.at(0)).not.toBe(table);
    expect(resolved.at(1)).not.toBe(textBox);
    expect(resolved.at(2) === unchanged).toBe(true);
    const resolvedTable = resolved.at(0);
    const resolvedTextBox = resolved.at(1);
    expect(resolvedTable?.kind).toBe("table");
    expect(resolvedTextBox?.kind).toBe("textBox");
    if (
      resolvedTable?.kind !== "table" ||
      resolvedTextBox?.kind !== "textBox"
    ) {
      return;
    }
    expect(
      resolvedTable.rows
        .at(0)
        ?.cells.at(0)
        ?.blocks.map((block) => expectParagraphFlowBlock(block).attrs?.spacing),
    ).toEqual([{ after: 0 }, { before: 0 }]);
    expect(
      resolvedTextBox.content.map((block) =>
        block.kind === "paragraph" ? block.attrs?.spacing : undefined,
      ),
    ).toEqual([{ after: 0 }, { before: 0 }]);
    expect(tableFirst.attrs?.spacing?.after).toBe(8);
    expect(textBoxFirst.attrs?.spacing?.after).toBe(9);
  });
});

describe("resolveParagraphGap", () => {
  test("uses the larger side by default and adds both in compatibility mode", () => {
    expect(
      resolveParagraphGap({ before: 7, after: 11, adjacent: undefined }),
    ).toBe(11);
    expect(resolveParagraphGap({ before: 7, after: 11, adjacent: "add" })).toBe(
      18,
    );
  });
});
