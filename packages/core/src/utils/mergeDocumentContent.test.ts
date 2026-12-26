// mergeDocumentContent is the general replacement for hand-merging a parsed
// document's content blocks onto another document (e.g. `fromMarkdown`'s
// output onto a styled preset): appending `source.package.document.content`
// directly is unsafe once `source` carries its own numbering, because
// `fromMarkdown` mints small numIds (1, 2, …) that collide with a preset's
// reserved numbering (see stellaStyle.ts's `createLegalNumbering`, which
// reserves numId 1-5 for clause/definitions/recitals/parties/bullet). A
// colliding markdown list silently renders with the preset's clause/
// definition marker instead of a plain bullet/number.

import { panic } from "better-result";
import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  MAX_REVISION_ID,
  paragraphNumberingReference,
  paragraphNumberingReferenceId,
} from "@stll/docx-core/model";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createDocx } from "../docx/rezip";
import { docxToMarkdown } from "../docx/server/docxToMarkdown";
import { fromMarkdown } from "../markdown/fromMarkdown";
import { createStellaStyleDocumentPreset } from "../style-sets/stellaStyle";
import type {
  BlockContent,
  Document,
  Paragraph,
  Table,
  TableCell,
} from "../types/document";
import { createEmptyDocument } from "./createDocument";
import { mergeDocumentContent } from "./mergeDocumentContent";

const CLEAN = {
  annotations: "strip",
  trackedChanges: "clean",
  comments: "strip",
  hyperlinks: "inline",
  footnotes: "strip",
} as const;

const clauseParagraph = (text: string): Paragraph => ({
  type: "paragraph",
  formatting: {
    numPr: paragraphNumberingReference({ numId: 1, ilvl: 0 }),
    styleId: "ClauseParagraph1",
  },
  content: [{ type: "run", formatting: {}, content: [{ type: "text", text }] }],
});

const stellaTargetWithClause = (): Document => {
  const target = createEmptyDocument({
    preset: createStellaStyleDocumentPreset(),
  });
  target.package.document.content = [clauseParagraph("Clause text.")];
  return target;
};

describe("mergeDocumentContent", () => {
  test(
    "repeated merges keep numbering unique and bounded across loaded id ranges",
    async () => {
      await assertProperty(
        fc.property(
          fc.uniqueArray(
            fc.oneof(
              fc.constant(MAX_REVISION_ID),
              fc.constant(MAX_REVISION_ID - 1),
              fc.integer({ min: 1, max: MAX_REVISION_ID }),
            ),
            { minLength: 1, maxLength: 5 },
          ),
          (loadedIds) => {
            const source = fromMarkdown("1. Imported list");
            const abstract = source.package.numbering?.abstractNums.at(0);
            const instance = source.package.numbering?.nums.at(0);
            if (abstract === undefined || instance === undefined)
              panic("Source list has no numbering definitions");
            const target = createEmptyDocument();
            target.package.numbering = {
              abstractNums: loadedIds.map((id) => ({
                ...abstract,
                abstractNumId: id,
              })),
              nums: loadedIds.map((id) => ({
                ...instance,
                numId: id,
                abstractNumId: id,
              })),
            };
            const firstMerge = mergeDocumentContent(target, source);
            expect(mergeDocumentContent(target, source)).toEqual(firstMerge);
            const merged = mergeDocumentContent(firstMerge, source);
            const numIds = (merged.package.numbering?.nums ?? []).map(
              ({ numId }) => numId,
            );
            const abstractIds = (
              merged.package.numbering?.abstractNums ?? []
            ).map(({ abstractNumId }) => abstractNumId);
            expect(new Set(numIds).size).toBe(numIds.length);
            expect(new Set(abstractIds).size).toBe(abstractIds.length);
            for (const id of [...numIds, ...abstractIds]) {
              expect(Number.isInteger(id)).toBe(true);
              expect(id).toBeGreaterThanOrEqual(0);
              expect(id).toBeLessThanOrEqual(MAX_REVISION_ID);
            }
            for (const block of merged.package.document.content) {
              if (block.type !== "paragraph") continue;
              const numId = paragraphNumberingReferenceId(
                block.formatting?.numPr,
              );
              if (numId !== undefined) expect(numIds).toContain(numId);
            }
          },
        ),
        {
          numRuns: 80,
          id: "repeated merges keep numbering unique and bounded across loaded id ranges",
        },
      );
    },
    propertyTestTimeout(10_000),
  );

  test("appends source content and merges numbering definitions", () => {
    const target = stellaTargetWithClause();
    const merged = mergeDocumentContent(
      target,
      fromMarkdown("1. first\n2. second"),
    );

    expect(merged.package.document.content).toHaveLength(3);
    // Target's own reserved numbering (numId 1-5) is untouched.
    expect(
      merged.package.numbering?.nums.filter((num) => num.numId <= 5),
    ).toEqual(target.package.numbering?.nums);
  });

  test("does not mutate either input document", () => {
    const target = stellaTargetWithClause();
    const source = fromMarkdown("1. first\n2. second");
    const targetContentLength = target.package.document.content.length;
    const sourceNumIds = source.package.numbering?.nums.map((num) => num.numId);

    mergeDocumentContent(target, source);

    expect(target.package.document.content).toHaveLength(targetContentLength);
    expect(source.package.numbering?.nums.map((num) => num.numId)).toEqual(
      sourceNumIds,
    );
  });

  test("remaps a colliding source numId above the target's existing range", () => {
    const target = stellaTargetWithClause();
    const source = fromMarkdown("1. first\n2. second");
    // fromMarkdown mints numId 1 for its first list — the same id Stella's
    // preset reserves for clause numbering.
    expect(source.package.numbering?.nums.map((num) => num.numId)).toEqual([1]);

    const merged = mergeDocumentContent(target, source);
    const mergedListParagraph = merged.package.document.content.find(
      (block) => block.type === "paragraph" && block.listRendering,
    );
    expect(mergedListParagraph?.type).toBe("paragraph");
    const remappedNumId =
      mergedListParagraph?.type === "paragraph"
        ? paragraphNumberingReferenceId(mergedListParagraph.formatting?.numPr)
        : undefined;
    expect(remappedNumId).toBeGreaterThan(5);
  });

  test("createDocx(merged) succeeds and round-trips both lists correctly", async () => {
    const target = stellaTargetWithClause();
    const merged = mergeDocumentContent(
      target,
      fromMarkdown("1. first\n2. second\n\n- bullet"),
    );

    const bytes = await createDocx(merged);
    const markdown = await docxToMarkdown(bytes, CLEAN);

    // The markdown list keeps its own identity (plain "1."/"- "), not
    // Stella's clause "(a)"/definitions marker.
    expect(markdown).toContain("1. first\n2. second");
    expect(markdown).toContain("- bullet");

    // The preset's clause paragraph still renders with clause numbering
    // (decimal at level 0), not a plain unnumbered paragraph.
    const clauseLine = markdown
      .split("\n")
      .find((line) => line.includes("Clause text."));
    expect(clauseLine).toMatch(/^1[.)]?\s+Clause text\.$/);
  });

  test("remaps a colliding numId inside a nested table (table cell containing a table)", () => {
    const target = stellaTargetWithClause();
    const listItem = fromMarkdown("1. first").package.document.content[0];
    if (!listItem || listItem.type !== "paragraph") {
      throw new Error("expected fromMarkdown to produce a list paragraph");
    }

    const nestedTable: Table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [listItem] }],
        },
      ],
    };
    const outerTable: Table = {
      type: "table",
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: [nestedTable] }],
        },
      ],
    };
    const source: Document = {
      ...fromMarkdown("1. first"),
      package: {
        ...fromMarkdown("1. first").package,
        document: {
          ...fromMarkdown("1. first").package.document,
          content: [outerTable],
        },
      },
    };

    const merged = mergeDocumentContent(target, source);
    const mergedOuterTable = merged.package.document.content.at(-1);
    if (mergedOuterTable?.type !== "table") {
      throw new Error(
        "expected the merged content to end with the outer table",
      );
    }
    const mergedNestedTable = mergedOuterTable.rows[0]?.cells[0]?.content[0];
    if (mergedNestedTable?.type !== "table") {
      throw new Error("expected the outer cell to contain the nested table");
    }
    const mergedParagraph = mergedNestedTable.rows[0]?.cells[0]?.content[0];

    expect(mergedParagraph?.type).toBe("paragraph");
    const remappedNumId =
      mergedParagraph?.type === "paragraph"
        ? paragraphNumberingReferenceId(mergedParagraph.formatting?.numPr)
        : undefined;
    // Remapped above the target's reserved numId range (1-5), not left at
    // the colliding numId 1 fromMarkdown minted.
    expect(remappedNumId).toBeGreaterThan(5);
  });

  test("a table cell block control survives numbering remapping", () => {
    const control = {
      type: "blockSdt",
      properties: { sdtType: "richText" },
      content: [] as BlockContent[],
    } satisfies Extract<BlockContent, { type: "blockSdt" }>;
    const cell: TableCell = { type: "tableCell", content: [control] };
    const table: Table = {
      type: "table",
      rows: [{ type: "tableRow", cells: [cell] }],
    };

    const target = stellaTargetWithClause();
    const source: Document = {
      ...fromMarkdown("1. first"),
      package: {
        ...fromMarkdown("1. first").package,
        document: {
          ...fromMarkdown("1. first").package.document,
          content: [table],
        },
      },
    };

    expect(() => mergeDocumentContent(target, source)).not.toThrow();

    const merged = mergeDocumentContent(target, source);
    const mergedTable = merged.package.document.content.at(-1);
    if (mergedTable?.type !== "table") {
      throw new Error("expected the merged content to end with the table");
    }
    expect(mergedTable.rows[0]?.cells[0]?.content[0]).toEqual(control);
  });

  test("recurses into a top-level blockSdt content control", () => {
    const target = stellaTargetWithClause();
    const listItem = fromMarkdown("1. first").package.document.content[0];
    if (!listItem || listItem.type !== "paragraph") {
      throw new Error("expected fromMarkdown to produce a list paragraph");
    }

    const sdt: Extract<BlockContent, { type: "blockSdt" }> = {
      type: "blockSdt",
      properties: { sdtType: "richText" },
      content: [listItem],
    };
    const source: Document = {
      ...fromMarkdown("1. first"),
      package: {
        ...fromMarkdown("1. first").package,
        document: {
          ...fromMarkdown("1. first").package.document,
          content: [sdt],
        },
      },
    };

    const merged = mergeDocumentContent(target, source);
    const mergedSdt = merged.package.document.content.at(-1);
    if (mergedSdt?.type !== "blockSdt") {
      throw new Error("expected the merged content to end with the blockSdt");
    }
    const mergedParagraph = mergedSdt.content[0];
    expect(mergedParagraph?.type).toBe("paragraph");
    const remappedNumId =
      mergedParagraph?.type === "paragraph"
        ? paragraphNumberingReferenceId(mergedParagraph.formatting?.numPr)
        : undefined;
    expect(remappedNumId).toBeGreaterThan(5);
  });
});
