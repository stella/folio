import { describe, expect, test } from "bun:test";

import { SHAPE_TYPE_VALUES } from "../../../types/documentEnumValues";
import { schema } from "../../schema";
import { parseTextBoxShapeType, parseTextBoxWordArt } from "./TextBoxExtension";

describe("TextBoxExtension toDOM border", () => {
  const styleOf = (attrs: Record<string, unknown>): string => {
    const node = schema.node("textBox", attrs, [
      schema.node("paragraph", null, [schema.text("x")]),
    ]);
    const toDOM = node.type.spec.toDOM;
    if (!toDOM) {
      throw new Error("Expected textBox node to provide toDOM");
    }
    const domSpec = toDOM(node) as [string, Record<string, string>, number];
    return domSpec[1]["style"] ?? "";
  };

  test("draws no border for the explicit 'none' outline sentinel", () => {
    // `box-sizing: border-box` is always present, so assert on the border
    // shorthand specifically.
    expect(styleOf({ outlineStyle: "none" })).not.toContain("border:");
  });

  test("draws the default editor border when no outline is set", () => {
    expect(styleOf({})).toContain("border: 1px solid");
  });

  test("centers middle-aligned content", () => {
    expect(styleOf({ verticalAlign: "middle" })).toContain(
      "justify-content: center",
    );
  });

  test("bottom-aligns content", () => {
    expect(styleOf({ verticalAlign: "bottom" })).toContain(
      "justify-content: flex-end",
    );
  });

  test("applies a DrawingML transform about the text-box centre", () => {
    const style = styleOf({
      transform: "rotate(270deg) scaleX(-1) scaleY(-1)",
    });

    expect(style).toContain("transform: rotate(270deg) scaleX(-1) scaleY(-1)");
    expect(style).toContain("transform-origin: center center");
  });

  test("rejects transforms outside the carried DrawingML subset", () => {
    expect(() => styleOf({ transform: "skewX(10deg)" })).toThrow(
      "Expected DrawingML rotation and/or horizontal or vertical flips.",
    );
    expect(() => styleOf({ transform: "" })).toThrow(
      "Expected DrawingML rotation and/or horizontal or vertical flips.",
    );
  });

  test.each(["distributed", "justified"])(
    "does not approximate %s line alignment with block flex spacing",
    (verticalAlign) => {
      expect(styleOf({ verticalAlign })).not.toContain("justify-content:");
    },
  );
});

test("a copied text box carries its preset geometry", () => {
  const geometryAdjustments = '[{"name":"adj","formula":"val 5000"}]';
  const node = schema.node(
    "textBox",
    { shapeType: "roundRect", geometryAdjustments },
    [schema.node("paragraph")],
  );
  expect(node.type.spec.toDOM?.(node)).toEqual([
    "div",
    expect.objectContaining({
      "data-shape-type": "roundRect",
      "data-geometry-adjustments": geometryAdjustments,
    }),
    0,
  ]);
});

test("a pasted text box takes every preset, and not the model's name for a text box", () => {
  for (const value of SHAPE_TYPE_VALUES)
    expect(parseTextBoxShapeType(value)).toBe(
      value === "textBox" ? undefined : value,
    );
});

describe("TextBoxExtension WordArt DOM attrs", () => {
  test.each(['{"enabled":true}', '{"preset":7}', "not-json"])(
    "rejects malformed WordArt attr %s",
    (raw) => {
      expect(parseTextBoxWordArt(raw)).toBeUndefined();
    },
  );

  test("filters malformed adjustments while preserving valid metadata", () => {
    expect(
      parseTextBoxWordArt(
        '{"fromWordArt":true,"preset":"textWave1","adjustments":[{"name":"adj1","formula":"val 123"},{"name":7,"formula":"bad"}]}',
      ),
    ).toEqual({
      fromWordArt: true,
      preset: "textWave1",
      adjustments: [{ name: "adj1", formula: "val 123" }],
    });
    expect(
      parseTextBoxWordArt(
        '{"fromWordArt":true,"adjustments":[{"name":"adj1"}]}',
      ),
    ).toEqual({
      fromWordArt: true,
    });
  });
});
