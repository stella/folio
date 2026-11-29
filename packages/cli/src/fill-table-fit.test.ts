import { describe, expect, test } from "bun:test";

import { measureText } from "./cli-fonts";
import {
  cellFontOf,
  fitTableColumns,
  lineCount,
  measureCell,
} from "./fill-table-fit";

const sum = (values: readonly number[]): number =>
  values.reduce((total, value) => total + value, 0);

describe("fitTableColumns", () => {
  test("columns too many for their words still sum to the width", () => {
    const needs = Array.from({ length: 20 }, () => ({ word: 900, line: 900 }));
    const fit = fitTableColumns(needs, 9026);
    expect(sum(fit.widths)).toBe(9026);
    expect(fit).toMatchObject({ margin: 57, fits: false });
    expect(new Set(fit.widths).size).toBeLessThanOrEqual(2);
  });

  test("a narrow table grows its columns in proportion", () => {
    const fit = fitTableColumns(
      [
        { word: 20, line: 20 },
        { word: 40, line: 40 },
      ],
      1000,
      0,
    );
    expect(fit).toEqual({ widths: [333, 667], margin: 0, fits: true });
  });

  test("margins narrow just enough for the longest words", () => {
    const needs = Array.from({ length: 8 }, () => ({ word: 950, line: 950 }));
    const fit = fitTableColumns(needs, 9026);
    expect(fit.fits).toBe(true);
    expect(fit.margin).toBe(Math.floor((9026 - 8 * 950) / 16));
    for (const width of fit.widths)
      expect(width - 2 * fit.margin).toBeGreaterThanOrEqual(950 - 1);
  });

  test("the room beyond the words follows the longest lines", () => {
    const fit = fitTableColumns(
      [
        { word: 500, line: 500 },
        { word: 800, line: 20_000 },
      ],
      9026,
    );
    expect(fit.widths[0]).toBe(500 + 216);
    expect(sum(fit.widths)).toBe(9026);
  });

  test("stated relative widths never take a column below its longest word", () => {
    const fit = fitTableColumns(
      [
        { word: 2000, line: 2000 },
        { word: 100, line: 100 },
      ],
      9026,
      108,
      [1, 20],
    );
    expect(fit.widths[0]).toBe(2216);
  });
});

describe("measureCell", () => {
  const font = cellFontOf({ family: "Arial", halfPoints: 16 }, 22);

  test("bold runs and capitals measure wider than plain text", () => {
    const plain = measureCell([{ text: "Amendment" }], font).lines[0]?.words[0];
    const bold = measureCell([{ text: "Amendment", bold: true }], font).lines[0]
      ?.words[0];
    const caps = measureCell([{ text: "Amendment" }], { ...font, caps: true })
      .lines[0]?.words[0];
    expect(bold).toBeGreaterThan(plain ?? 0);
    expect(caps).toBeGreaterThan(plain ?? 0);
    expect(plain).toBeGreaterThanOrEqual(measureText("Amendment", font));
  });

  test("line breaks start new lines and words wrap at the column width", () => {
    const { lines } = measureCell([{ text: "jedna dvě\ntři" }], font);
    expect(lines.map(({ words }) => words.length)).toEqual([2, 1]);
    expect(lineCount(lines, 100_000)).toBe(2);
    expect(lineCount(lines, 1)).toBeGreaterThan(3);
  });
});
