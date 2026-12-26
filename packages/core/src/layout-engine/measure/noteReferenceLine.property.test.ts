import { expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../../test/property-testing";
import type { Run } from "../types";
import { withFakeTextMeasure } from "./__tests__/fakeTextMeasure";
import { measureParagraph, NO_FIELD_VALUES } from "./measureParagraph";

setDefaultTimeout(propertyTestTimeout(30_000));

const words = fc
  .array(
    fc.integer({ min: 1, max: 12 }).map((length) => `${"a".repeat(length)} `),
    { maxLength: 8 },
  )
  .map((parts) => parts.join(""));

test("a note reference stands on the line of its own sign", async () => {
  await withFakeTextMeasure(async () => {
    await assertProperty(
      fc.property(
        words,
        fc.constantFrom("*", "††", "(note)"),
        words,
        fc.integer({ min: 40, max: 200 }),
        fc.integer({ min: 0, max: 2 }),
        (before, sign, after, width, pageBoundaries) => {
          const textRuns = (text: string): Run[] =>
            text === "" ? [] : [{ kind: "text", text, fontSize: 11 }];
          const runs: Run[] = [
            ...textRuns(before),
            {
              kind: "text",
              text: "",
              fontSize: 11,
              footnoteRefId: 1,
              noteMarkSource: "custom",
            },
            ...Array.from({ length: pageBoundaries }, (): Run => ({
              kind: "renderedPageBreak",
            })),
            ...textRuns(sign),
            ...textRuns(after),
          ];
          const reference = runs.findIndex(
            (run) => run.kind === "text" && run.footnoteRefId !== undefined,
          );
          const signRun = reference + 1 + pageBoundaries;
          const { lines } = measureParagraph(
            { kind: "paragraph", id: "note", runs },
            width,
            { fieldValues: NO_FIELD_VALUES },
          );
          const holding = lines.flatMap(({ fromRun, toRun }, index) =>
            fromRun <= reference && reference <= toRun ? [index] : [],
          );
          const signLine = lines.findIndex(
            ({ toRun, toChar }) =>
              toRun > signRun || (toRun === signRun && toChar > 0),
          );
          expect(holding).toEqual([signLine]);
        },
      ),
      { id: "a note reference stands on the line of its sign" },
    );
  });
});
