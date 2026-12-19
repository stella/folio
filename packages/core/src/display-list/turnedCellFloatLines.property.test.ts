import { describe, expect, test } from "bun:test";
/**
 * Both painters wrap a turned cell's text alike around the pictures floating
 * in it: the display list a PDF is written from turns the cell's text and
 * wraps each paragraph along the cell's height around the floats, where the
 * cell's flow places it, as the editor's page painter does.
 */
import fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { layoutDocument } from "../layout-engine/index";
import { withFakeTextMeasure } from "../layout-engine/measure/__tests__/fakeTextMeasure";
import { measureBlocks } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import { resolveEffectiveParagraphSpacingTree } from "../layout-engine/paragraphSpacing";
import type {
  ImageRun,
  ParagraphBlock,
  TableBlock,
  TextRun,
} from "../layout-engine/types";
import {
  fakeDocument,
  type FakeElement,
} from "../layout-painter/__tests__/fakeDom";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import { PARAGRAPH_CLASS_NAMES } from "../layout-painter/renderParagraph";
import { renderTableFragment } from "../layout-painter/renderTable";
import { readPaintedEnd } from "../utils/paintedPositions";
import { buildDisplayList } from "./build/buildDisplayList";
import { HIT_REGION_KINDS } from "./primitives";
import type { DisplayHitRegion, DisplayPrimitive } from "./types";

const EMU_PER_PX = 9525;

type TurnedFloatCase = {
  readonly direction: "btLr" | "tbRl";
  readonly rowHeight: number;
  readonly columnWidth: number;
  /** Each paragraph's word lengths. */
  readonly paragraphs: readonly (readonly number[])[];
  /** Which paragraph anchors the picture, modulo how many there are. */
  readonly anchor: number;
  readonly picture: {
    readonly width: number;
    readonly height: number;
    readonly side: "left" | "right";
    readonly below: number;
  };
};

const turnedFloatArbitrary = fc.record({
  direction: fc.constantFrom("btLr", "tbRl"),
  rowHeight: fc.integer({ min: 80, max: 260 }),
  columnWidth: fc.integer({ min: 60, max: 160 }),
  paragraphs: fc.array(
    fc.array(fc.integer({ min: 1, max: 9 }), { minLength: 2, maxLength: 14 }),
    { minLength: 1, maxLength: 3 },
  ),
  anchor: fc.nat(),
  picture: fc.record({
    width: fc.integer({ min: 8, max: 60 }),
    height: fc.integer({ min: 8, max: 60 }),
    side: fc.constantFrom("left", "right"),
    below: fc.integer({ min: 0, max: 40 }),
  }),
}) satisfies fc.Arbitrary<TurnedFloatCase>;

const tableOf = (spec: TurnedFloatCase): TableBlock => {
  const anchor = spec.anchor % spec.paragraphs.length;
  let position = 1;
  const blocks = spec.paragraphs.map((words, index): ParagraphBlock => {
    const pmStart = position;
    position += 1;
    const runs: (TextRun | ImageRun)[] = [];
    if (index === anchor) {
      runs.push({
        kind: "image",
        src: "picture.png",
        width: spec.picture.width,
        height: spec.picture.height,
        displayMode: "float",
        wrapType: "square",
        position: {
          horizontal: { relativeTo: "column", align: spec.picture.side },
          vertical: {
            relativeTo: "paragraph",
            posOffset: spec.picture.below * EMU_PER_PX,
          },
        },
        pmStart: position,
        pmEnd: position + 1,
      });
      position += 1;
    }
    const text = words.map((length) => "w".repeat(length)).join(" ");
    runs.push({
      kind: "text",
      text,
      pmStart: position,
      pmEnd: position + text.length,
    });
    position += text.length + 1;
    return {
      kind: "paragraph",
      id: `p${String(index)}`,
      runs,
      pmStart,
      pmEnd: position,
    };
  });
  return {
    kind: "table",
    id: "turned",
    columnWidths: [spec.columnWidth],
    rows: [
      {
        id: "row",
        height: spec.rowHeight,
        heightRule: "exact",
        cells: [
          {
            id: "cell",
            padding: { top: 4, right: 4, bottom: 4, left: 4 },
            textDirection: spec.direction,
            blocks,
          },
        ],
      },
    ],
  };
};

/** Where each line region ends, and whether one sits in a turned group. */
const displayLineEnds = (
  primitives: readonly DisplayPrimitive[],
  regions: readonly DisplayHitRegion[],
  turned: boolean,
  found: { ends: number[]; turned: boolean },
): { ends: number[]; turned: boolean } => {
  for (const region of regions) {
    const end = region.model?.pmRange?.end;
    if (region.kind === HIT_REGION_KINDS.line && end !== undefined) {
      found.ends.push(end);
      found.turned ||= turned;
    }
    displayLineEnds([], region.children, turned, found);
  }
  for (const primitive of primitives) {
    if (primitive.kind === "rotateGroup") {
      displayLineEnds(primitive.children, primitive.regions, true, found);
    } else if (primitive.kind === "clipGroup") {
      displayLineEnds(primitive.children, primitive.regions, turned, found);
    }
  }
  return found;
};

/** Where the furthest painted range under `element` ends. */
const paintedEnd = (element: FakeElement): number | undefined => {
  const ends = [
    readPaintedEnd(element),
    ...element.children.map(paintedEnd),
  ].filter((end) => end !== undefined);
  return ends.length > 0 ? Math.max(...ends) : undefined;
};

const painterLineEnds = (element: FakeElement, ends: number[] = []) => {
  if (element.className === PARAGRAPH_CLASS_NAMES.line) {
    const end = paintedEnd(element);
    if (end !== undefined) {
      ends.push(end);
    }
    return ends;
  }
  for (const child of element.children) {
    painterLineEnds(child, ends);
  }
  return ends;
};

const checkTurnedFloatLines = (spec: TurnedFloatCase): void => {
  withFakeTextMeasure(() => {
    const block = tableOf(spec);
    const pageSize = { w: 600, h: 800 };
    const margins = { top: 40, right: 40, bottom: 40, left: 40 };
    const measures = measureBlocks(
      resolveEffectiveParagraphSpacingTree([block]),
      pageSize.w - margins.left - margins.right,
      NO_FIELD_VALUES,
    );
    const measure = measures.at(0);
    if (measure?.kind !== "table") {
      throw new Error("expected a table measure");
    }
    const layout = layoutDocument(
      resolveEffectiveParagraphSpacingTree([block]),
      measures,
      { pageSize, margins },
    );
    const fragment = layout.pages.at(0)?.fragments.at(0);
    if (fragment?.kind !== "table") {
      throw new Error("expected a table fragment");
    }
    const page = buildDisplayList({
      layout,
      blockLookup: new Map([["turned", { block, measure }]]),
      cellTextMode: "print",
    }).pages.at(0);
    const tableEl = renderTableFragment(
      fragment,
      block,
      measure,
      { ...testPageFields(), section: "body" },
      { document: fakeDocument },
      // SAFETY: the painter built this element through `fakeDocument`.
    ) as unknown as FakeElement;
    const displayed = displayLineEnds(
      page?.primitives ?? [],
      page?.regions ?? [],
      false,
      { ends: [], turned: false },
    );
    expect(displayed.turned).toBe(true);
    expect(displayed.ends.toSorted((a, b) => a - b)).toEqual(
      painterLineEnds(tableEl).toSorted((a, b) => a - b),
    );
  });
};

describe("turned table cells with floats on both painters", () => {
  test(
    "both painters turn the text and end its lines alike around the floats",
    () => {
      assertProperty(fc.property(turnedFloatArbitrary, checkTurnedFloatLines), {
        numRuns: 100,
        id: "turned table cell lines wrap alike around floats",
      });
    },
    propertyTestTimeout(60_000),
  );
});
