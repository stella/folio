import { describe, expect, test } from "bun:test";

import { layoutDocument } from "../../layout-engine/index";
import {
  fixedCharWidth,
  withFakeTextMeasure,
} from "../../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../../layout-engine/paragraphSpacing";
import type {
  FlowBlock,
  ParagraphBlock,
  TableBlock,
  TableCell,
  TextBoxBlock,
} from "../../layout-engine/types";
import type { DisplayHitRegion, DisplayPrimitive } from "../types";
import { buildDisplayList } from "./buildDisplayList";

const WIDTH = 300;
const MARGINS = { top: 100, right: 50, bottom: 100, left: 50 };
const ROW_HEIGHT = 30;

const para = (id: string, text: string): ParagraphBlock => ({
  kind: "paragraph",
  id,
  runs: [{ kind: "text", text }],
});

type BoxOptions = Partial<
  Pick<TextBoxBlock, "content" | "wrapType" | "height">
>;

const box = (id: string, options: BoxOptions = {}): TextBoxBlock => ({
  kind: "textBox",
  id,
  width: 200,
  height: 90,
  fillColor: "#FF0000",
  content: [para(`${id}-text`, "Box")],
  displayMode: "float",
  wrapType: "behind",
  position: {
    horizontal: { relativeTo: "column", posOffset: 0 },
    vertical: { relativeTo: "paragraph", posOffset: 0 },
  },
  ...options,
});

const table = (
  id: string,
  blocks: FlowBlock[],
  cell: Partial<TableCell> = {},
): TableBlock => ({
  kind: "table",
  id,
  columnWidths: [WIDTH - 20],
  rows: [{ id: `${id}-row`, cells: [{ id: `${id}-cell`, blocks, ...cell }] }],
});

const measured = (blocks: FlowBlock[]) => {
  const measures = measureBlocks(
    resolveEffectiveParagraphSpacingTree(blocks),
    WIDTH,
    NO_FIELD_VALUES,
  );
  return { blocks, measures, height: 60 };
};

type Stories = {
  body: FlowBlock[];
  header?: FlowBlock[];
  note?: FlowBlock[];
  /** Body blocks that belong to an endnote. */
  endnote?: readonly string[];
};

const pageOf = ({ body, header, note, endnote = [] }: Stories) => {
  const { measures } = measured(body);
  const layout = layoutDocument(body, measures, {
    pageSize: { w: WIDTH + 100, h: 500 },
    margins: MARGINS,
  });
  const page = layout.pages[0];
  if (!page) throw new TypeError("Missing page");
  if (note) {
    page.footnoteIds = [1];
    page.footnoteReservedHeight = 80;
  }
  const list = buildDisplayList({
    layout,
    blockLookup: new Map(
      body.map((block, index) => {
        const measure = measures[index];
        if (!measure) throw new TypeError("Missing measure");
        const id = String(block.id);
        return [
          id,
          {
            block,
            measure,
            ...(endnote.includes(id)
              ? { noteStory: { kind: "endnote" as const, noteId: 7 } }
              : {}),
          },
        ];
      }),
    ),
    ...(header ? { headerContent: measured(header) } : {}),
    ...(note
      ? {
          footnoteContentById: new Map([
            [1, { id: 1, displayNumber: "1", ...measured(note) }],
          ]),
        }
      : {}),
  });
  const painted = list.pages[0];
  if (!painted) throw new TypeError("Missing painted page");
  return painted;
};

type Clips = readonly { top: number; bottom: number }[];

/** The page's text and box fills in paint order, with the clips around each. */
const paintOrder = (
  primitives: readonly DisplayPrimitive[],
  clips: Clips = [],
): { name: string; clips: Clips }[] =>
  primitives.flatMap((primitive) => {
    if (primitive.kind === "glyphRun") {
      return [{ name: primitive.text, clips }];
    }
    if (primitive.kind === "rect") {
      const { r, g } = primitive.fill ?? {};
      if (r === 255 && g === 0) return [{ name: "fill", clips }];
      return r === 204 ? [{ name: "shading", clips }] : [];
    }
    if (primitive.kind === "clipGroup") {
      const { yPx, heightPx } = primitive.rect;
      return paintOrder(primitive.children, [
        ...clips,
        { top: yPx, bottom: yPx + heightPx },
      ]);
    }
    return "children" in primitive ? paintOrder(primitive.children, clips) : [];
  });

const namesOf = (stories: Stories) =>
  paintOrder(pageOf(stories).primitives).map(({ name }) => name);

const storyOf = (
  regions: readonly DisplayHitRegion[],
  blockId: string,
): unknown => {
  for (const region of regions) {
    if (region.kind === "textBox" && region.model?.blockId === blockId) {
      return region.model.story;
    }
    const inner = storyOf(region.children, blockId);
    if (inner !== undefined) return inner;
  }
  return undefined;
};

const inFakeMeasure = (check: () => void) => {
  withFakeTextMeasure(check, { charWidth: fixedCharWidth(5) });
};

const NOTED = [para("n", "First"), table("t", [para("c", "Cell"), box("b")])];

describe("a text box behind the text", () => {
  test.each<[string, Stories, string[]]>([
    ["body", { body: NOTED }, ["fill", "Box", "First", "Cell"]],
    [
      "header",
      { body: [para("a", "Body")], header: NOTED },
      ["fill", "Box", "First", "Cell", "Body"],
    ],
    [
      "footnote",
      { body: [para("a", "Body")], note: NOTED },
      ["Body", "fill", "Box", "First", "Cell"],
    ],
    [
      "footnote, outside a table",
      { body: [para("a", "Body")], note: [para("n", "First"), box("b")] },
      ["Body", "fill", "Box", "First"],
    ],
  ])("paints under all text of its %s", (_, stories, expected) => {
    inFakeMeasure(() => {
      expect(namesOf(stories)).toEqual(expected);
    });
  });

  test.each(["inFront", "behind"] as const)(
    "stays above the fill of a box %s the text that holds it",
    (wrapType) => {
      inFakeMeasure(() => {
        const outer = box("outer", {
          wrapType,
          content: [table("t", [para("c", "Cell"), box("b")])],
        });
        const names = namesOf({ body: [para("a", "Body"), outer] });
        expect(names.filter((name) => name !== "Body")).toEqual([
          "fill",
          "fill",
          "Box",
          "Cell",
        ]);
      });
    },
  );

  test("in a nested table keeps the clip and the shading of the outer cell", () => {
    inFakeMeasure(() => {
      const outer = table("o", [table("n", [para("c", "Cell"), box("b")])], {
        background: "#CCCCCC",
      });
      const [row] = outer.rows;
      if (!row) throw new TypeError("Missing row");
      row.height = ROW_HEIGHT;
      row.heightRule = "exact";
      const painted = paintOrder(pageOf({ body: [outer] }).primitives);
      expect(painted.map(({ name }) => name)).toEqual([
        "fill",
        "Box",
        "shading",
        "Cell",
      ]);
      expect(painted[0]?.clips).toEqual([
        { top: MARGINS.top, bottom: MARGINS.top + ROW_HEIGHT },
      ]);
    });
  });

  test("in an endnote's table names the endnote", () => {
    inFakeMeasure(() => {
      const { regions } = pageOf({ body: NOTED, endnote: ["n", "t"] });
      expect(storyOf(regions, "b")).toMatchObject({ kind: "endnote" });
    });
  });
});
