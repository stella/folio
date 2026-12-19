import { expect, test } from "bun:test";

import { fakeDocument } from "./__tests__/fakeDom";
import { renderLine } from "./renderParagraph";

test("the text line box leaves the reserved trailing space inside the row", () => {
  for (const advance of [20, 30, 40]) {
    const row = renderLine(
      { kind: "paragraph", id: "p", runs: [{ kind: "text", text: "A" }] },
      {
        fromRun: 0,
        toRun: 0,
        fromChar: 0,
        toChar: 1,
        width: 10,
        ascent: 14,
        descent: 4,
        lineHeight: advance,
        ...(advance === 20 ? {} : { textHeight: 20 }),
      },
      undefined,
      fakeDocument,
    );
    expect(row.style.height).toBe(`${advance}px`);
    expect(row.style.lineHeight).toBe("20px");
  }
});
