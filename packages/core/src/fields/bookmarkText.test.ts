import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type {
  FieldRun,
  FlowBlock,
  ParagraphBlock,
  TextBoxBlock,
  TextRun,
} from "../layout-engine/types";
import type { BookmarkRange } from "./bookmarkRanges";
import { buildBookmarkText as textInRanges } from "./bookmarkText";

const text = (value: string): TextRun => ({ kind: "text", text: value });

const para = (
  id: string,
  runs: (TextRun | FieldRun)[],
  bookmarks?: string[],
): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs,
  ...(bookmarks ? { bookmarks } : {}),
});

/** Give every run and paragraph the positions a document gives them. */
const placed = (blocks: readonly FlowBlock[]) => {
  const ranges: BookmarkRange[] = [];
  let position = 1;
  const place = (block: FlowBlock): FlowBlock => {
    if (block.kind === "textBox") {
      return {
        ...block,
        content: block.content.map((child) => {
          const next = place(child);
          return next.kind === "paragraph" || next.kind === "table"
            ? next
            : child;
        }),
      };
    }
    if (block.kind !== "paragraph") return block;
    const pmStart = position;
    position += 1;
    const from = position;
    const runs = block.runs.map((run) => {
      const start = run.pmStart ?? position;
      position =
        start + (run.kind === "text" ? Math.max(run.text.length, 1) : 1);
      return { ...run, pmStart: start, pmEnd: position };
    });
    for (const name of block.bookmarks ?? []) {
      ranges.push({
        name,
        from,
        to: position,
        paragraphs: [pmStart],
        partlyHidden: new Map(),
      });
    }
    position += 1;
    return { ...block, runs, pmStart, pmEnd: position };
  };
  return { blocks: blocks.map(place), ranges };
};

/** The text of bookmarks around their whole paragraphs. */
const buildBookmarkText = (
  authored: readonly FlowBlock[],
  inputs?: Parameters<typeof textInRanges>[2],
) => {
  const { blocks, ranges } = placed(authored);
  return textInRanges(blocks, ranges, inputs);
};

describe("buildBookmarkText", () => {
  test("maps each bookmark to its paragraph's trimmed text", () => {
    const blocks: FlowBlock[] = [
      para("h1", [text("  Section 1. Definitions  ")], ["_Ref1"]),
      para("body", [text("ignored")]),
      para("h2", [text("Schedule A")], ["_Ref2", "_Alt"]),
    ];

    const map = buildBookmarkText(blocks);

    expect(map.get("_Ref1")).toBe("Section 1. Definitions");
    expect(map.get("_Ref2")).toBe("Schedule A");
    expect(map.get("_Alt")).toBe("Schedule A");
    expect(map.size).toBe(3);
  });

  test("includes cached field results in paragraph text", () => {
    const field: FieldRun = {
      kind: "field",
      fieldType: "OTHER",
      instruction: "SEQ Figure",
      fallback: "1",
    };
    const blocks: FlowBlock[] = [
      para("h", [text("Figure "), field, text(": Caption")], ["_Ref1"]),
    ];

    expect(buildBookmarkText(blocks).get("_Ref1")).toBe("Figure 1: Caption");
  });

  test("includes live field results in paragraph text", () => {
    const field: FieldRun = {
      kind: "field",
      fieldType: "OTHER",
      instruction: "SEQ Figure \\* ROMAN",
      fallback: "I",
      pmStart: 12,
    };
    const blocks: FlowBlock[] = [
      para("h", [text("Figure "), field, text(": Caption")], ["_Ref1"]),
    ];

    expect(
      buildBookmarkText(blocks, { seqValues: new Map([[12, 4]]) }).get("_Ref1"),
    ).toBe("Figure IV: Caption");
    expect(
      buildBookmarkText(blocks, {
        fieldValues: new Map([[12, { type: "fixed", text: "V" }]]),
        seqValues: new Map([[12, 4]]),
      }).get("_Ref1"),
    ).toBe("Figure V: Caption");
  });

  // ECMA-376 §17.16.5.51: a plain REF field inserts the bookmarked text without
  // the paragraph's automatic numbering; paragraph numbers are only inserted
  // when a numbering switch (\n, \r, \w) is present.
  test("omits automatic list markers from plain bookmark text", () => {
    const blocks: FlowBlock[] = [
      {
        ...para("h", [text("Definitions")], ["_Heading"]),
        attrs: { listMarker: "1." },
      },
      {
        ...para("hidden", [text("Hidden marker")], ["_Hidden"]),
        attrs: { listMarker: "2.", listMarkerHidden: true },
      },
      {
        ...para("tight", [text("No space")], ["_Tight"]),
        attrs: { listMarker: "3.", listMarkerSuffix: "nothing" },
      },
    ];

    const map = buildBookmarkText(blocks);

    expect(map.get("_Heading")).toBe("Definitions");
    expect(map.get("_Hidden")).toBe("Hidden marker");
    expect(map.get("_Tight")).toBe("No space");
  });

  test(
    "plain bookmark text is invariant to any list marker configuration",
    async () => {
      await fc.assert(
        fc.property(
          fc
            .string({ minLength: 1, maxLength: 40 })
            .filter((s) => s.trim() !== ""),
          fc.string({ minLength: 1, maxLength: 12 }),
          fc.boolean(),
          fc.constantFrom("tab" as const, "space" as const, "nothing" as const),
          (body, marker, hidden, suffix) => {
            const withMarker: ParagraphBlock = {
              ...para("p", [text(body)], ["_Ref"]),
              attrs: {
                listMarker: marker,
                listMarkerHidden: hidden,
                listMarkerSuffix: suffix,
              },
            };
            const withoutMarker = para("p", [text(body)], ["_Ref"]);
            expect(buildBookmarkText([withMarker]).get("_Ref")).toBe(
              buildBookmarkText([withoutMarker]).get("_Ref"),
            );
          },
        ),
        propertyConfig(),
      );
    },
    propertyTestTimeout(15_000),
  );

  test("maps bookmarks inside text boxes", () => {
    const textBox: TextBoxBlock = {
      kind: "textBox",
      id: "box",
      width: 240,
      content: [para("inside", [text("Inside shape")], ["_ShapeRef"])],
    };

    expect(buildBookmarkText([textBox]).get("_ShapeRef")).toBe("Inside shape");
  });

  test("returns empty when no paragraph carries a bookmark", () => {
    const blocks: FlowBlock[] = [para("a", [text("x")])];
    expect(buildBookmarkText(blocks).size).toBe(0);
  });
});
