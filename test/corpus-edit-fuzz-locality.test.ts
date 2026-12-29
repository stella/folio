import { describe, expect, test } from "bun:test";

import { unrelatedPartChanges } from "./corpus-edit-fuzz-locality";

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

describe("direct edits of a bound XML leaf", () => {
  const data = "customXml/item1.xml";
  const sample = (
    first: string,
    second: string,
    path = "/root/value[2]",
    extra = "",
  ) =>
    partsOf({
      "word/document.xml":
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body><w:sdt><w:sdtPr><w:text/><w:dataBinding w:xpath="' +
        path +
        '" w:storeItemID="A"/></w:sdtPr><w:sdtContent><w:p w14:paraId="1"><w:r><w:t>' +
        second +
        "</w:t></w:r></w:p></w:sdtContent></w:sdt></w:body></w:document>",
      "customXml/_rels/item1.xml.rels":
        '<Relationships><Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>',
      "customXml/itemProps1.xml":
        '<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="A"/>',
      [data]:
        "<root>" +
        extra +
        "<value>" +
        first +
        "</value><value>" +
        second +
        "</value></root>",
    });
  for (const [operation, expected] of [
    [
      { type: "replaceInBlock", blockId: "1", find: "old", replace: "new" },
      "new",
    ],
    [{ type: "insertAfterBlock", blockId: "1", text: "more" }, "old\nmore"],
  ] as const) {
    test(operation.type + " changes only the requested value", () => {
      const before = sample("old", "old");
      const changed = (after: Map<string, Uint8Array>) =>
        unrelatedPartChanges(before, after, operation);
      expect(changed(sample("old", expected))).toEqual([]);
      expect(changed(sample(expected, "old"))).toEqual([data]);
      expect(changed(sample("old", expected, undefined, " "))).toEqual([data]);
      expect(changed(sample("old", expected, "/root/value[1]"))).toEqual([
        data,
      ]);
      expect(changed(sample("old", expected + "!"))).toEqual([data]);
      expect(
        unrelatedPartChanges(before, sample("old", expected), {
          ...operation,
          blockId: "2",
        }),
      ).toEqual([data]);
    });
  }
});
