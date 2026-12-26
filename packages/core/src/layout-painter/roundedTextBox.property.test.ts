import { afterEach, beforeEach, describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  monospaceText,
  roundedBoxCase,
} from "../layout-engine/measure/__tests__/roundedTextBoxes";
import { measureTextBoxBlock } from "../layout-engine/measure/measureBlocks";
import { NO_FIELD_VALUES } from "../layout-engine/measure/measureParagraph";
import {
  getMeasureProvider,
  setMeasureProvider,
} from "../layout-engine/measure/measureProvider";
import { DEFAULT_TEXTBOX_MARGINS } from "../layout-engine/types";
import type { TextBoxBlock, TextBoxMeasure } from "../layout-engine/types";
import { testPageFields } from "./__tests__/testPageFields";
import { renderTextBoxFragment } from "./renderTextBox";

const installed = getMeasureProvider();

beforeEach(() => {
  setMeasureProvider({ ...installed, ...monospaceText });
});

afterEach(() => {
  setMeasureProvider(installed);
});

type FakeElement = {
  dataset: Record<string, string>;
  style: Record<string, string>;
};

const fakeDocument = {
  createElement: (): FakeElement => ({ dataset: {}, style: {} }),
} as unknown as Document;

const px = (value: string | undefined): number =>
  value === undefined ? 0 : Number.parseFloat(value);

/** The frame the painter draws; the content is left out, its lines are measured already. */
const paintFrame = (block: TextBoxBlock, measure: TextBoxMeasure) => {
  const { style } = renderTextBoxFragment(
    {
      kind: "textBox",
      blockId: block.id,
      x: 0,
      y: 0,
      width: measure.width,
      height: measure.height,
    },
    { ...block, content: [] },
    { ...measure, innerMeasures: [] },
    { ...testPageFields(), section: "body" },
    { document: fakeDocument },
  );
  const [top = 0, right = 0, bottom = 0, left = 0] = (style.padding ?? "")
    .split(" ")
    .map(px);
  return {
    cornerRadius: px(style.borderRadius),
    padding: { top, right, bottom, left },
  };
};

/** `roundRect` as the preset shape definitions state it. */
const expectedCorner = (
  { width, height }: TextBoxMeasure,
  adjustment = 16_667,
) => {
  const pinned = Math.min(50_000, Math.max(0, adjustment));
  const cornerRadius = (Math.min(width, height) * pinned) / 100_000;
  return { cornerRadius, inset: (cornerRadius * 29_289) / 100_000 };
};

const expectPaintedAsMeasured = (
  block: TextBoxBlock,
  adjustment: number | undefined,
  measure: TextBoxMeasure,
) => {
  const painted = paintFrame(block, measure);
  const margins = block.margins ?? DEFAULT_TEXTBOX_MARGINS;
  const { cornerRadius, inset } = expectedCorner(measure, adjustment);
  expect(painted.cornerRadius).toBeCloseTo(cornerRadius, 4);
  for (const side of ["top", "right", "bottom", "left"] as const) {
    expect(painted.padding[side]).toBeCloseTo(margins[side] + inset, 4);
  }

  // A square box with the painted padding as its margins breaks the same lines
  // and needs the same room: the text was measured for what is painted.
  const square = measureTextBoxBlock(
    { ...block, shapeType: "rect", margins: painted.padding },
    NO_FIELD_VALUES,
  );
  expect(square.innerMeasures).toEqual(measure.innerMeasures);
  expect(square.height).toBeCloseTo(measure.height, 4);
  expect(square.width).toBeCloseTo(measure.width, 4);
};

describe("rounded text box", () => {
  test(
    "paints the corners and the padding its lines were measured with",
    async () => {
      await assertProperty(
        fc.property(roundedBoxCase, ({ block, adjustment }) => {
          expectPaintedAsMeasured(
            block,
            adjustment,
            measureTextBoxBlock(block, NO_FIELD_VALUES),
          );
        }),
        { numRuns: 300, id: "rounded text boxes paint as measured" },
      );
    },
    propertyTestTimeout(30_000),
  );
});
