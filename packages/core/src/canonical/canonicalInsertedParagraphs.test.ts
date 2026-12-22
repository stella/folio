import { expect, test } from "bun:test";

import { buildTextBoxTableDocument } from "../__tests__/textBoxTableDocument";
import { parseDocx } from "../docx/parser";
import { paragraphsPutIn } from "./canonicalInsertedParagraphs";

const paragraph = (paraId: string) => ({
  type: "paragraph" as const,
  paraId,
  content: [],
});

test("only changed records contribute ids, regardless of story length", () => {
  let reads = 0;
  const content = Array.from({ length: 2000 }, (_, index) => ({
    type: "paragraph" as const,
    content: [],
    get paraId() {
      reads += 1;
      return (index + 1).toString(16).padStart(8, "0");
    },
  }));
  const before = { content };
  expect(paragraphsPutIn({ before, after: { content } })).toEqual([]);
  expect(reads).toBe(0);
  const changed = content.slice();
  changed.splice(1000, 1, paragraph("000003E9"), paragraph("0000AAAA"));
  expect(paragraphsPutIn({ before, after: { content: changed } })).toEqual([
    "0000AAAA",
  ]);
  expect(reads).toBe(1);
});

test("moving existing blocks around an insertion does not mint ids", () => {
  const first = paragraph("0000000A");
  const second = paragraph("0000000B");
  expect(
    paragraphsPutIn({
      before: { content: [first, second] },
      after: { content: [second, paragraph("0000000C"), first] },
    }),
  ).toEqual(["0000000C"]);
});

test("ids include paragraphs inside controls, text boxes and tables in document order", async () => {
  const {
    package: { document },
  } = await parseDocx(await buildTextBoxTableDocument());
  expect(
    paragraphsPutIn({
      before: { content: [] },
      after: {
        content: [
          {
            type: "blockSdt",
            properties: { sdtType: "richText" },
            content: document.content,
          },
        ],
      },
    }),
  ).toEqual(["22000001", "22000002", "22000003", "22000004"]);
});
