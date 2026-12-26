import { beforeEach, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { LineBreakRun, ParagraphBlock, Run } from "../types";
import { installFixedWidthProvider } from "./__tests__/fixedWidthProvider";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";
import { blankLineFont } from "./paragraphMeasureShared";

setDefaultTimeout(propertyTestTimeout(30_000));
beforeEach(installFixedWidthProvider);

const size = fc.integer({ min: 6, max: 40 });
const face = fc.constantFrom("Arial", "Georgia", "Courier New");

test("a break sizes its blank line by its own font, and by the default where it states none", async () => {
  await assertProperty(
    fc.property(
      fc.record({ size, face, alternate: face }),
      fc.record(
        { fontSize: size, fontFamily: face, bold: fc.boolean() },
        { requiredKeys: [] },
      ),
      (defaults, stated) => {
        const ending: LineBreakRun = { kind: "lineBreak", ...stated };
        const { source, run } = blankLineFont(
          {
            runs: [{ kind: "tab" }, ending],
            attrs: {
              defaultFontSize: defaults.size,
              defaultFontFamily: defaults.face,
              defaultAlternateFontFamily: defaults.alternate,
            },
          },
          { fromRun: 0, fromChar: 0, toRun: 1, toChar: 0 },
        );
        expect(source).toBe("break");
        expect(run.fontSize).toBe(stated.fontSize ?? defaults.size);
        expect(run.fontFamily).toBe(stated.fontFamily ?? defaults.face);
        expect(run.alternateFontFamily).toBe(
          stated.fontFamily === undefined ? defaults.alternate : undefined,
        );
        expect(run.bold).toBe(stated.bold);
      },
    ),
    { id: "a break sizes its blank line by its own font" },
  );
});

test("a blank last line of a list item is as high as the item's larger mark", async () => {
  await assertProperty(
    fc.property(size, fc.integer({ min: 1, max: 20 }), (markSize, more) => {
      const lastLineHeight = (last: Run): number | undefined => {
        const block: ParagraphBlock = {
          kind: "paragraph",
          id: "item",
          runs: [
            { kind: "text", text: "Item", fontSize: 6, fontFamily: "Arial" },
            { kind: "lineBreak", fontSize: 6, fontFamily: "Arial" },
            last,
          ],
          attrs: {
            defaultFontSize: 6,
            defaultFontFamily: "Arial",
            paragraphMarkFont: { fontSize: markSize, fontFamily: "Arial" },
            listParagraphMarkFontSize: markSize + more,
          },
        };
        return measureParagraph(block, 1000, {
          fieldValues: NO_FIELD_VALUES,
        }).lines.at(-1)?.lineHeight;
      };
      expect(lastLineHeight({ kind: "tab", fontSize: 6 })).toBe(
        lastLineHeight({
          kind: "text",
          text: "x",
          fontSize: markSize + more,
          fontFamily: "Arial",
        }),
      );
    }),
    { id: "a list item's blank last line takes its larger mark" },
  );
});
