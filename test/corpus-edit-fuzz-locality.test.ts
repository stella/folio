import { describe, expect, test } from "bun:test";

import { unrelatedPartChanges } from "./corpus-edit-fuzz-locality.ts";

const encoder = new TextEncoder();
const partsOf = (texts: Record<string, string>): Map<string, Uint8Array> =>
  new Map(
    Object.entries(texts).map(([name, text]) => [name, encoder.encode(text)]),
  );

const NORMAL = `<w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`;
const HEADING = `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/></w:style>`;
const stylesOf = (...styles: string[]): string =>
  `<w:styles>${styles.join("")}</w:styles>`;

const BEFORE = {
  "word/document.xml": "<w:document/>",
  "word/styles.xml": stylesOf(NORMAL),
  "word/_rels/document.xml.rels": "<Relationships/>",
};
const HEADING_AFTER = {
  type: "insertAfterBlock",
  blockId: "1",
  text: "Terms",
  styleId: "Heading2",
};
const MERGE = { type: "mergeBlockWithNext", blockId: "1" };

const changes = (
  after: Record<string, string>,
  operation: Parameters<typeof unrelatedPartChanges>[2],
  before: Record<string, string> = BEFORE,
): string[] =>
  unrelatedPartChanges(
    partsOf(before),
    partsOf({ ...before, ...after }),
    operation,
  );

describe("parts an edit may touch", () => {
  test("a comment writes its text and its thread", () => {
    const comment = {
      "word/comments.xml": "<w:comments/>",
      "word/commentsExtended.xml": "<w15:commentsEx/>",
    };
    expect(changes(comment, { type: "commentOnRange" })).toEqual([]);
    expect(changes(comment, { type: "replaceInBlock" })).toEqual(
      Object.keys(comment),
    );
  });

  test("a requested style may be added, and nothing else beside it", () => {
    const added = { "word/styles.xml": stylesOf(NORMAL, HEADING) };
    expect(changes(added, HEADING_AFTER)).toEqual([]);
    expect(
      changes(added, {
        ...MERGE,
        mergedParagraphProperties: { styleId: "Heading2" },
      }),
    ).toEqual([]);
    for (const [styles, operation] of [
      [stylesOf(NORMAL, HEADING), MERGE],
      [stylesOf(HEADING), HEADING_AFTER],
      [stylesOf(NORMAL.replace("Normal", "Changed"), HEADING), HEADING_AFTER],
      [stylesOf(NORMAL, HEADING, HEADING), HEADING_AFTER],
    ] as const) {
      expect(changes({ "word/styles.xml": styles }, operation)).toEqual([
        "word/styles.xml",
      ]);
    }
  });

  test("a style in a package without styles brings the part and its announcement", () => {
    const { "word/styles.xml": styles, ...withoutStyles } = BEFORE;
    expect(
      changes(
        {
          "word/styles.xml": styles,
          "word/_rels/document.xml.rels":
            "<Relationships><!-- --></Relationships>",
        },
        HEADING_AFTER,
        withoutStyles,
      ),
    ).toEqual([]);
  });

  test("a merge into a list writes the list's definition", () => {
    const list = { "word/numbering.xml": "<w:numbering/>" };
    expect(
      changes(list, {
        ...MERGE,
        mergedParagraphProperties: { numbering: { kind: "newList" } },
      }),
    ).toEqual([]);
    expect(changes(list, MERGE)).toEqual(["word/numbering.xml"]);
  });

  test("an unrelated part may be neither changed, added nor removed", () => {
    const { "word/styles.xml": _styles, ...removed } = BEFORE;
    expect(changes({ "word/footnotes.xml": "<x/>" }, MERGE)).toEqual([
      "word/footnotes.xml",
    ]);
    expect(
      unrelatedPartChanges(partsOf(BEFORE), partsOf(removed), MERGE),
    ).toEqual(["word/styles.xml"]);
  });
});
