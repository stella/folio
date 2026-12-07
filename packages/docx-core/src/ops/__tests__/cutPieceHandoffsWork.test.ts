import { expect, spyOn, test } from "bun:test";

import type { Document, Paragraph } from "../../model/document";
import * as ids from "../ids";
import { cutPieceHandoffs } from "../rangeReplacement";
import { OP_STORIES } from "../types";

const document = (text: string): Document => ({
  package: {
    document: {
      content: Array.from({ length: 16 }, (_, index): Paragraph => ({
        type: "paragraph",
        paraId: ids.formatParaId(0x10000000 + index),
        content: [
          {
            type: "run",
            content: [{ type: "text", text: `${text} ${index}` }],
          },
        ],
      })),
    },
  },
});

test("an edit that cut no record takes no census of the story", () => {
  const census = spyOn(ids, "identityKeysIn");
  try {
    expect(
      cutPieceHandoffs({
        before: document("Clause"),
        after: document("Section"),
        story: OP_STORIES.MAIN,
      }),
    ).toEqual([]);
    expect(census).not.toHaveBeenCalled();
  } finally {
    census.mockRestore();
  }
});
