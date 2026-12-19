import { describe, expect, test } from "bun:test";

import { readCellClipRect } from "../tests/support/cellClipInset";

const BOX = { width: 200, height: 80 };

describe("readCellClipRect", () => {
  test.each([
    {
      clipPath: "inset(-12px calc(100% - 150px) calc(100% + 30px) -50px)",
      kept: { top: -12, right: 150, bottom: -30, left: -50 },
    },
    {
      clipPath: "inset(0px calc(100% - 200px) calc(100% - 80px) 0px)",
      kept: { top: 0, right: 200, bottom: 80, left: 0 },
    },
    {
      clipPath:
        "inset(calc(50% - 10.5px) calc(50% + 2px) calc(50% - 1e-3px) calc(50% + 0px))",
      kept: { top: 29.5, right: 98, bottom: 40.001, left: 100 },
    },
    {
      clipPath: "inset(0.25px 1px 2px 3px)",
      kept: { top: 0.25, right: 199, bottom: 78, left: 3 },
    },
  ])("reads the painter's form $clipPath", ({ clipPath, kept }) => {
    const read = readCellClipRect(clipPath, BOX);
    expect(read.top).toBeCloseTo(kept.top, 9);
    expect(read.right).toBeCloseTo(kept.right, 9);
    expect(read.bottom).toBeCloseTo(kept.bottom, 9);
    expect(read.left).toBeCloseTo(kept.left, 9);
  });

  test.each([
    "none",
    "",
    "inset()",
    "inset(10px)",
    "inset(10px 20px)",
    "inset(10px 20px 30px)",
    "inset(10px 20px 30px 40px 50px)",
    "inset(10px 20px 30px 40px round 5px)",
    "inset(10px 20px 30px 40px) padding-box",
    "inset(10px 20px 30px 40px",
    "inset(10% 20px 30px 40px)",
    "inset(10px 20px 30px 4em)",
    "inset(10px calc() 30px 40px)",
    "inset(10px calc(100% -) 30px 40px)",
    "inset(10px calc(100% 20px) 30px 40px)",
    "inset(10px calc(100% - 20px + 1px) 30px 40px)",
    "inset(10px calc(75% - 20px) 30px 40px)",
    "inset(10px calc(-20px + 100%) 30px 40px)",
    "inset(.px 20px 30px 40px)",
    "inset(1e999px 20px 30px 40px)",
    "inset(10px  20px 30px 40px)",
    "polygon(0 0, 10px 0, 10px 10px)",
  ])("rejects %p", (clipPath) => {
    expect(() => readCellClipRect(clipPath, BOX)).toThrow(TypeError);
  });
});
