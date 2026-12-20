import { expect, test } from "bun:test";

import { renderEnvelope, successEnvelope } from "./output";

test("a change names its part unless it is the body, and what an unsupported one records", () => {
  const change = { id: "1", type: "insertion", author: "Ann", text: "new" };
  const { stdout } = renderEnvelope({
    envelope: successEnvelope({
      result: [
        { ...change, part: { type: "story", story: { type: "main" } } },
        {
          ...change,
          part: { type: "story", story: { type: "footnote", noteId: 2 } },
        },
        {
          ...change,
          type: "unsupported",
          text: "",
          element: "w:rPrChange",
          part: { type: "styles" },
        },
      ],
    }),
    format: "text",
    tool: "read_changes",
  });
  expect(stdout.trimEnd().split("\n")).toEqual([
    "#1 insertion by Ann: new",
    "#1 insertion in footnote 2 by Ann: new",
    "#1 unsupported in styles by Ann: w:rPrChange, kept as it is",
  ]);
});
