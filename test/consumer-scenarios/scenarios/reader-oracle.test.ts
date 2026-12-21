import assert from "node:assert/strict";
import { test } from "node:test";

import type { FolioAIParagraphBlock } from "@stll/folio-core/ai-edits";
import { paragraphNumberingFromSlots } from "@stll/folio-core/docx";
import { fromMarkdown } from "@stll/folio-core/markdown";
import { FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION } from "@stll/folio-core/server";

import {
  directNumberedDocument,
  listDocument,
  notesDocument,
  openReviewer,
  packDocument,
} from "../support/documents.ts";
import { htmlTableViews } from "../support/html-table-views.ts";
import { assertReadersAgree } from "../support/invariants.ts";
import { createRandom } from "../support/random.ts";
import { contentView, markdownViews, readAll } from "../support/readers.ts";

test("loose list separators preserve empty and populated nested items", () => {
  const parent = {
    text: "Parent",
    kind: "listItem",
    number: "(bullet)",
  } as const;
  const emptyNested = [
    parent,
    { text: "", kind: "listItem", number: "(bullet)" },
  ] as const;
  assert.deepEqual(markdownViews("- Parent\n\n  -", emptyNested), emptyNested);
  const nestedBullet = [
    parent,
    { text: "Child", kind: "listItem", number: "(bullet)" },
  ] as const;
  assert.deepEqual(
    markdownViews("- Parent\n\n  - Child", nestedBullet),
    nestedBullet,
  );
  const nestedOrdered = [
    parent,
    { text: "Child", kind: "listItem", number: "1." },
  ] as const;
  assert.deepEqual(
    markdownViews("- Parent\n\n  1. Child", nestedOrdered),
    nestedOrdered,
  );
  assert.throws(
    () => markdownViews("- Parent\n  -", emptyNested),
    /Unsupported list item Markdown token: heading/u,
  );
  assert.throws(
    () => markdownViews("- Parent\n\n\n  -", emptyNested),
    /Unsupported list item Markdown token: space/u,
  );
  // An item with no words writes its marker alone; its child follows.
  const emptyParent = [
    { text: "", kind: "listItem", number: "(bullet)" },
    { text: "Child", kind: "listItem", number: "(bullet)" },
  ] as const;
  assert.deepEqual(markdownViews("-\n  - Child", emptyParent), emptyParent);
  assert.deepEqual(
    markdownViews("- Parent\n\n  -\n    - Child", [parent, ...emptyParent]),
    [parent, ...emptyParent],
  );
});

test("Markdown HTML tables use the literal-text oracle", () => {
  const html =
    "<table><tr><td>0007</td><td><strong>true</strong></td></tr></table>";
  const expected = htmlTableViews(html);
  assert.deepEqual(expected, [
    { text: "0007", kind: "paragraph" },
    { text: "true", kind: "paragraph" },
  ]);
  assert.deepEqual(markdownViews(html, expected), expected);
});

type Document = ReturnType<typeof fromMarkdown>;
type Numbering = NonNullable<Document["package"]["numbering"]>;
type NumberingLevel = Numbering["abstractNums"][number]["levels"][number];
type Paragraph = Extract<
  Document["package"]["document"]["content"][number],
  { type: "paragraph" }
>;
type Table = Extract<
  Document["package"]["document"]["content"][number],
  { type: "table" }
>;

const paragraphs = (texts: readonly string[]) =>
  texts.map((text) => ({ text, kind: "paragraph" as const }));

const listGlyphDocument = async (): Promise<Uint8Array> => {
  const document = fromMarkdown("Bullet glyph\n\nLetter item");
  const bulletId = 91;
  const letterId = 92;
  const level = (
    numFmt: NumberingLevel["numFmt"],
    lvlText: string,
  ): NumberingLevel => ({
    ilvl: 0,
    start: 1,
    numFmt,
    lvlText,
    suffix: "space",
    pPr: { indentLeft: 0, indentFirstLine: 0 },
  });
  const numbering = document.package.numbering ?? {
    abstractNums: [],
    nums: [],
  };
  numbering.abstractNums.push(
    {
      abstractNumId: bulletId,
      multiLevelType: "singleLevel",
      levels: [level("bullet", "o")],
    },
    {
      abstractNumId: letterId,
      multiLevelType: "singleLevel",
      levels: [level("lowerLetter", "%1.")],
    },
  );
  numbering.nums.push(
    { numId: bulletId, abstractNumId: bulletId },
    { numId: letterId, abstractNumId: letterId },
  );
  document.package.numbering = numbering;
  const paragraphBlocks = document.package.document.content.filter(
    (
      block,
    ): block is Extract<
      Document["package"]["document"]["content"][number],
      { type: "paragraph" }
    > => block.type === "paragraph",
  );
  const bullet = paragraphBlocks.find((paragraph) =>
    paragraph.content.some(
      (item) =>
        item.type === "run" &&
        item.content.some(
          (run) => run.type === "text" && run.text === "Bullet glyph",
        ),
    ),
  );
  const letter = paragraphBlocks.find((paragraph) =>
    paragraph.content.some(
      (item) =>
        item.type === "run" &&
        item.content.some(
          (run) => run.type === "text" && run.text === "Letter item",
        ),
    ),
  );
  if (!bullet || !letter)
    throw new Error("Numbering fixture paragraphs are missing");
  bullet.formatting = {
    ...bullet.formatting,
    numPr: paragraphNumberingFromSlots({ numId: bulletId, ilvl: 0 }),
  };
  letter.formatting = {
    ...letter.formatting,
    numPr: paragraphNumberingFromSlots({ numId: letterId, ilvl: 0 }),
  };
  return packDocument(document);
};

const numberedTableDocument = async (
  format: "decimal" | "bullet" = "decimal",
  rendering: "gfm" | "html" = "gfm",
  words = true,
): Promise<Uint8Array> => {
  const document = fromMarkdown(
    "## Terms\n\n| Service | Value |\n| --- | --- |\n| Term | Included |",
  );
  const numId = 93;
  const numbering = document.package.numbering ?? {
    abstractNums: [],
    nums: [],
  };
  numbering.abstractNums.push({
    abstractNumId: numId,
    multiLevelType: "singleLevel",
    levels: [
      {
        ilvl: 0,
        start: 3,
        numFmt: format,
        lvlText: format === "bullet" ? "o" : "%1.",
        suffix: "space",
        pPr: { indentLeft: 0, indentFirstLine: 0 },
      },
    ],
  });
  numbering.nums.push({ numId, abstractNumId: numId });
  document.package.numbering = numbering;
  const table = document.package.document.content.find(
    (block): block is Table => block.type === "table",
  );
  const cell = table?.rows.at(1)?.cells.at(0);
  const paragraph = cell?.content.find(
    (block): block is Paragraph => block.type === "paragraph",
  );
  if (!paragraph || !cell || !table)
    throw new Error("Numbered table cell fixture is missing");
  if (rendering === "html") {
    cell.formatting = { ...cell.formatting, gridSpan: 2 };
    table.rows.at(1)?.cells.splice(1, 1);
  }
  paragraph.formatting = {
    ...paragraph.formatting,
    numPr: paragraphNumberingFromSlots({ numId, ilvl: 0 }),
  };
  if (!words) paragraph.content = [];
  return packDocument(document);
};

test("uses package numFmt to distinguish an alphabetic bullet glyph from a letter list", async () => {
  const bytes = await listGlyphDocument();
  const views = await readAll(bytes);
  assert.deepEqual(
    views.getContent.map(({ text, number }) => ({ text, number })),
    [
      { text: "Bullet glyph", number: "(bullet)" },
      { text: "Letter item", number: "a." },
    ],
  );
  assert.deepEqual(views.markdown, views.getContentAsMarkdown);
  await assertReadersAgree(bytes, "alphabetic bullet glyph reader fixture");
});

test("parses Markdown block boundaries while retaining source hard breaks", () => {
  const cases = [
    {
      markdown: "First line  \nSecond line\\\nThird line\n\nNext paragraph",
      texts: ["First line\nSecond line\nThird line", "Next paragraph"],
      first: "First line\nSecond line\nThird line",
    },
    {
      markdown:
        "First line  \nSecond line\\\nThird line  \nFourth line\n\nNext paragraph",
      texts: [
        "First line\nSecond line\nThird line\nFourth line",
        "Next paragraph",
      ],
      first: "First line\nSecond line\nThird line\nFourth line",
    },
  ];
  for (const { markdown, texts, first } of cases) {
    assert.deepEqual(markdownViews(markdown, paragraphs(texts)), [
      { text: first, kind: "paragraph" },
      { text: "Next paragraph", kind: "paragraph" },
    ]);
  }
});

test("ignores opaque images and compares visible link text", () => {
  const markdown =
    "Text ![diagram](data:image/svg+xml,%3Csvg%3E(a(b))%3C/svg%3E) [visible text](https://example.test/a_(b))";
  assert.deepEqual(
    markdownViews(markdown, paragraphs(["Text  visible text"])),
    [{ text: "Text  visible text", kind: "paragraph" }],
  );
  assert.deepEqual(markdownViews("![diagram](./images/diagram.png)", []), []);
  assert.deepEqual(
    markdownViews("## ![diagram](./images/diagram.png)", []),
    [],
  );
  const heading = {
    text: "Diagram",
    kind: "heading",
    headingLevel: 2,
  } as const;
  assert.deepEqual(
    markdownViews(
      "## [![diagram](./images/diagram.png)](https://example.test)\n\n## Diagram",
      [heading],
    ),
    [heading],
  );
  assert.throws(
    () => markdownViews("Unexpected paragraph", []),
    /more text blocks/u,
  );
  assert.throws(() => markdownViews("#", []), /more text blocks/u);
});

test("reads a numbered heading with no words as its label alone", () => {
  const expected = [
    { text: "", kind: "heading", headingLevel: 1, number: "1." },
    { text: "Agreement", kind: "heading", headingLevel: 1 },
  ] as const;
  assert.deepEqual(markdownViews("# 1.\n\n# Agreement", expected), expected);
  // Words still differ from the label they would follow.
  assert.notDeepEqual(
    markdownViews("# 1. Terms\n\n# Agreement", expected),
    expected,
  );
});

test("reads a bulleted heading with no words as its glyph alone", async () => {
  const document = fromMarkdown("# Agreement\n\n# Gone\n\n## Terms");
  const numId = 94;
  const numbering = document.package.numbering ?? {
    abstractNums: [],
    nums: [],
  };
  numbering.abstractNums.push({
    abstractNumId: numId,
    multiLevelType: "singleLevel",
    levels: [
      {
        ilvl: 0,
        start: 1,
        numFmt: "bullet",
        lvlText: "•",
        suffix: "space",
        pPr: { indentLeft: 0, indentFirstLine: 0 },
      },
    ],
  });
  numbering.nums.push({ numId, abstractNumId: numId });
  document.package.numbering = numbering;
  const heading = document.package.document.content.filter(
    (block): block is Paragraph => block.type === "paragraph",
  )[1];
  if (!heading) throw new Error("Bulleted heading fixture is missing");
  heading.content = [];
  heading.formatting = {
    ...heading.formatting,
    numPr: paragraphNumberingFromSlots({ numId, ilvl: 0 }),
  };
  const bytes = await packDocument(document);
  const views = await readAll(bytes);
  assert.deepEqual(views.markdown, [
    { text: "Agreement", kind: "heading", headingLevel: 1 },
    { text: "Terms", kind: "heading", headingLevel: 2 },
  ]);
  await assertReadersAgree(bytes, "empty bulleted heading reader fixture");
  // Another glyph is text, not the bullet.
  const expected = [
    { text: "", kind: "heading", headingLevel: 1, number: "(bullet)" },
  ] as const;
  assert.deepEqual(
    markdownViews("# •", [{ ...expected[0], bulletGlyph: "•" }]),
    expected,
  );
  assert.notDeepEqual(
    markdownViews("# o", [{ ...expected[0], bulletGlyph: "•" }]),
    expected,
  );
});

test("keeps a numbered table cell label in the Markdown comparison", async () => {
  const bytes = await numberedTableDocument();
  const views = await readAll(bytes);
  assert.ok(views.markdown.some(({ text }) => text === "3. Term"));
  assert.deepEqual(views.markdown, views.getContentAsMarkdown);

  const mutated = views.markdown.map((block) =>
    block.text === "3. Term" ? { ...block, text: "4. Term" } : block,
  );
  assert.notDeepEqual(mutated, views.getContentAsMarkdown);
  await assertReadersAgree(bytes, "numbered table cell reader fixture");
});

test("reads a numbered table cell with no words as its label alone", async () => {
  for (const rendering of ["gfm", "html"] as const) {
    const bytes = await numberedTableDocument("decimal", rendering, false);
    const views = await readAll(bytes);
    assert.ok(views.markdown.some(({ text }) => text === "3."));
    assert.deepEqual(views.markdown, views.getContentAsMarkdown);
    await assertReadersAgree(bytes, `${rendering} empty numbered table cell`);
  }
});

test("normalizes bullet table cells in GFM and HTML without hiding changed text", async () => {
  for (const rendering of ["gfm", "html"] as const) {
    const bytes = await numberedTableDocument("bullet", rendering);
    const views = await readAll(bytes);
    assert.ok(
      views.getContent.some(
        ({ text, number }) => text === "Term" && number === "(bullet)",
      ),
    );
    assert.ok(views.markdown.some(({ text }) => text === "Term"));
    assert.deepEqual(views.markdown, views.getContentAsMarkdown);
    assert.notDeepEqual(
      views.markdown.map((block) =>
        block.text === "Term" ? { ...block, text: "Changed" } : block,
      ),
      views.getContentAsMarkdown,
    );
    await assertReadersAgree(
      bytes,
      `${rendering} bullet table cell reader fixture`,
    );
  }
  const expected = [
    { text: "Term", kind: "listItem" as const, number: "(bullet)" },
  ];
  assert.deepEqual(
    markdownViews("| - Term |\n| --- |", expected),
    paragraphs(["Term"]),
  );
  assert.notDeepEqual(
    markdownViews("| - Changed |\n| --- |", expected),
    paragraphs(["Term"]),
  );
  assert.deepEqual(
    markdownViews(
      "| - Literal prose |\n| --- |",
      paragraphs(["- Literal prose"]),
    ),
    paragraphs(["- Literal prose"]),
  );
});

test("keeps ordinary list reader agreement", async () => {
  await assertReadersAgree(
    await listDocument(),
    "ordinary list reader fixture",
  );
});

test("retains every rendered ordered-list label, including restarts", () => {
  const expected = [
    { text: "First", kind: "listItem", number: "1." },
    { text: "Restarted", kind: "listItem", number: "1." },
  ] as const;
  assert.deepEqual(markdownViews("1. First\n1. Restarted", expected), expected);
  assert.notDeepEqual(
    markdownViews("1. First\n2. Restarted", expected),
    expected,
  );
});

test("an undefined numbering level without a displayed marker reads as prose", () => {
  const formats = new Map([["7:0", "decimal"]]);
  const block = {
    id: "4207D525",
    text: "No marker",
    kind: "paragraph",
    statedNumbering: { kind: "inherit" },
    listReference: { numId: 7, level: 8 },
  } as const satisfies Pick<
    FolioAIParagraphBlock,
    "id" | "kind" | "text" | "statedNumbering" | "listReference"
  >;
  assert.deepEqual(contentView(block, formats), {
    text: "No marker",
    kind: "paragraph",
  });
  assert.throws(
    () => contentView({ ...block, displayLabel: "1." }, formats),
    /Missing numbering format for displayed label/,
  );
});

test("custom markers retain boundaries, hard breaks and actual rendered labels", () => {
  const cases = [
    { markers: ["(1)", "(2)", "(1)"] },
    { markers: ["a.", "b.", "a."] },
    { markers: ["i)", "ii)", "i)"] },
    { markers: ["1.", "(2)", "a."] },
  ];
  for (const { markers } of cases) {
    // The first item contains a marker-shaped hard-break line. It is one
    // source block; only a matching complete source prefix grants a split.
    const texts = [
      "First\n(a) stays inside the first item",
      "Second",
      "Restarted",
    ];
    const expected = texts.map((text, index) => {
      const number = markers.at(index);
      if (number === undefined)
        throw new Error("List-marker fixture is missing a label");
      return { text, kind: "listItem" as const, number };
    });
    const lines = expected.map(({ text, number }) => `${number} ${text}`);
    const markdown = lines.join("\n");
    assert.deepEqual(markdownViews(markdown, expected), expected);
    assert.throws(
      () => markdownViews(markdown.replace("Second", "Changed"), expected),
      /fewer text blocks/,
    );
    const secondMarker = markers.at(1);
    if (secondMarker === undefined)
      throw new Error("List-marker fixture is missing its second label");
    assert.notDeepEqual(
      markdownViews(markdown.replace(secondMarker, "wrong)"), expected),
      expected,
    );
    assert.throws(
      () => markdownViews(lines.slice(0, 2).join("\n"), expected),
      /fewer text blocks/,
    );
  }
});

test("removing the prose between custom-numbered blocks keeps every saved reader block", async () => {
  for (const mode of ["direct", "tracked-changes"] as const) {
    const reviewer = await openReviewer(await directNumberedDocument());
    const separator = reviewer
      .getContent()
      .find(({ text }) => text === "Unnumbered body text.");
    assert.ok(separator);
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode,
        operations: [
          {
            id: "delete-separator",
            type: "deleteBlock",
            blockId: separator.id,
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.equal(result.applied.length, 1);
    reviewer.acceptAll();
    await assertReadersAgree(
      new Uint8Array(await reviewer.toBuffer()),
      `adjacent custom labels ${mode}`,
    );
  }
});

test("generated empty list structure is accounted for before filtering reader content", async () => {
  const random = createRandom(436695225);
  const exercised = new Set<string>();
  for (const kind of ["nativeDecimal", "customDecimal", "bullet"] as const) {
    for (let sample = 0; sample < 12; sample++) {
      const count = 3 + random.int(4);
      const document = fromMarkdown(
        Array.from({ length: count }, (_, index) => `Clause ${index}`).join(
          "\n\n",
        ),
      );
      document.package.numbering = {
        abstractNums: [
          {
            abstractNumId: 7,
            multiLevelType: "singleLevel",
            levels: [
              {
                ilvl: 0,
                start: 1 + random.int(20),
                numFmt: kind === "bullet" ? "bullet" : "decimal",
                lvlText: {
                  bullet: "•",
                  customDecimal: "(%1)",
                  nativeDecimal: "%1.",
                }[kind],
                suffix: "space",
              },
            ],
          },
        ],
        nums: [{ numId: 7, abstractNumId: 7 }],
      };
      for (const [
        index,
        paragraph,
      ] of document.package.document.content.entries()) {
        assert.equal(paragraph.type, "paragraph");
        if (paragraph.type !== "paragraph") continue;
        paragraph.formatting = {
          numPr: paragraphNumberingFromSlots({ numId: 7, ilvl: 0 }),
        };
        // Every format exercises leading/trailing and adjacent empty markers,
        // with generated mixtures between them and a nonempty comparison block.
        if (
          index < 2 ||
          index === count - 1 ||
          (index !== 2 && random.chance(0.5))
        ) {
          paragraph.content =
            sample % 2 === 0
              ? []
              : [{ type: "run", content: [{ type: "text", text: " " }] }];
        }
      }
      await assertReadersAgree(
        await packDocument(document),
        `${kind} empty structure sample ${sample}`,
      );
      exercised.add(kind);
    }
  }
  assert.deepEqual([...exercised].sort(), [
    "bullet",
    "customDecimal",
    "nativeDecimal",
  ]);
});

test("empty list structure cannot hide a changed marker or an extra body block", () => {
  for (const marker of ["1.", "(1)"]) {
    const expected = [{ text: "", kind: "listItem" as const, number: marker }];
    assert.throws(
      () => markdownViews(marker === "1." ? "2." : "(2)", expected),
      /empty list marker/u,
    );
    assert.throws(
      () => markdownViews(`${marker}\n\nExtra text`, expected),
      /more text blocks/u,
    );
  }
});

test("partial numbered deletions retain empty structure across saved review resolution", async () => {
  let cases = 0;
  for (const text of ["Numbered clause one", "Numbered clause two"]) {
    let reviewer = await openReviewer(await directNumberedDocument());
    const target = reviewer.getContent().find((block) => block.text === text);
    assert.ok(target);
    const result = reviewer.applyDocumentOperations(
      {
        version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
        mode: "tracked-changes",
        operations: [
          { id: "s-1", type: "deleteBlock", blockId: target.id },
          {
            id: "s-2",
            type: "replaceInBlock",
            blockId: target.id,
            find: "Numbered",
            replace: "revised",
          },
        ],
      },
      { snapshot: reviewer.snapshot(), undefinedReferences: "refuse" },
    );
    assert.equal(result.applied.length, 1);
    reviewer = await openReviewer(
      new Uint8Array(await reviewer.toBuffer()),
      "Second Reviewer",
    );
    const deletion = reviewer
      .getChanges()
      .find((change) => change.type === "deletion");
    assert.ok(deletion);
    assert.equal(reviewer.acceptChange(deletion), true);
    const remaining = reviewer.getChanges().length;
    assert.ok(remaining > 0);
    assert.equal(reviewer.rejectAll().resolved, remaining);
    assert.equal(reviewer.getChanges().length, 0);
    const empty = reviewer.getContent().find((block) => block.id === target.id);
    assert.equal(empty?.text, "");
    assert.equal(empty?.kind, "listItem");
    await assertReadersAgree(
      new Uint8Array(await reviewer.toBuffer()),
      `partial deletion of ${text}`,
    );
    cases++;
  }
  assert.equal(cases, 2);
});

// The lexer treats exported footnote definitions as paragraph text; the body
// reader excludes note stories. Keep their trailer out of the body comparison.
test("separates appended exported note definitions from body paragraphs", () => {
  const expected = paragraphs(["Body1", "Endnote†"]);
  for (const definitions of [
    "[^1]: Footnote text\n[^e1]: Endnote text",
    "[^1]: **Footnote** text\n[^e1]: *Endnote* text",
    "[^1]: \n[^e1]: Endnote text",
  ]) {
    assert.deepEqual(
      markdownViews(`Body[^1]\n\nEndnote[^e1]\n\n${definitions}`, expected),
      expected,
    );
  }
});

test("note trailers cannot hide an extra body paragraph", () => {
  const expected = paragraphs(["Body1"]);
  for (const markdown of [
    "Body[^1]\n\nUnexpected body\n\n[^1]: Footnote text",
    "Body[^1]\n\n[^1]: Footnote text\n\nUnexpected body",
    "Body[^1]\n\n[^1]: Footnote text\nUnexpected body",
    "Body[^1]\n\nUnexpected body",
  ]) {
    assert.throws(
      () => markdownViews(markdown, expected),
      /Markdown contains (?:more text blocks than the source reader|malformed or unreferenced note definitions)/,
    );
  }
});

test("extracts visible nested inline text without losing leaf-token fallback text", () => {
  const cases = [
    { markdown: "Plain leaf text", text: "Plain leaf text" },
    { markdown: "**bold *nested* tail**", text: "bold nested tail" },
    {
      markdown: "~~deleted **bold *nested*** tail~~",
      text: "deleted bold nested tail",
    },
    {
      markdown: "[**linked *nested* text**](https://example.test/target)",
      text: "linked nested text",
    },
    {
      markdown: "Text `literal *stars*` tail",
      text: "Text literal *stars* tail",
    },
    { markdown: "Text \\*escaped\\* tail", text: "Text *escaped* tail" },
  ];
  for (const { markdown, text } of cases) {
    const expected = paragraphs([text]);
    assert.deepEqual(markdownViews(markdown, expected), expected);
  }
});

test("keeps packed footnote and endnote reader agreement", async () => {
  const bytes = await notesDocument();
  const views = await readAll(bytes);
  assert.deepEqual(views.markdown, views.getContentAsMarkdown);
  assert.equal(views.markdown.length, views.getContent.length);
  await assertReadersAgree(bytes, "footnote and endnote definition trailers");
});

// Definition recognition is narrower than a paragraph starting with [^...].
test("rejects malformed, duplicate and unreferenced note definitions", () => {
  const expected = paragraphs(["Body1"]);
  for (const definitions of [
    "[^1]: First\n[^1]: Duplicate",
    "[^2]: Unreferenced",
    "[^1]: First\nNot a definition",
  ]) {
    assert.throws(
      () => markdownViews(`Body[^1]\n\n${definitions}`, expected),
      /Markdown contains malformed or unreferenced note definitions/,
    );
  }
});

test("Markdown custom marker oracle recognizes legal indentation without hiding marker drift", () => {
  let cases = 0;
  for (const marker of ["1.2.", "i.", "a)", "(7)"]) {
    for (let indent = 0; indent <= 3; indent++) {
      const expected = [
        { kind: "listItem" as const, text: "First", number: marker },
        { kind: "listItem" as const, text: "Second", number: marker },
      ];
      const prefix = " ".repeat(indent);
      assert.deepEqual(
        markdownViews(
          `${prefix}${marker} First\n${prefix}${marker} Second`,
          expected,
        ),
        expected,
      );
      assert.notDeepEqual(
        markdownViews(
          `${prefix}wrong. First\n${prefix}${marker} Second`,
          expected,
        ),
        expected,
      );
      cases++;
    }
  }
  assert.equal(cases, 16);
});

test("a cell's paragraphs compare without their edge blanks", () => {
  const cell = {
    text: "Court reference number\n(will begin)",
    kind: "paragraph" as const,
    cellParagraphs: [
      { text: "Court reference number", kind: "paragraph" as const },
      { text: "(will begin)", kind: "paragraph" as const },
    ],
  };
  const view = [{ text: cell.text, kind: "paragraph" }];
  for (const markdown of [
    "| Court reference number <br>  (will begin) |\n| --- |",
    "<table><tr><td>Court reference number <br>  (will begin)</td></tr></table>",
  ])
    assert.deepEqual(markdownViews(markdown, [cell]), view, markdown);
});

test("an empty table cell bullet keeps its paragraph boundary", () => {
  const cell = {
    text: "Item\n",
    kind: "paragraph" as const,
    cellParagraphs: [
      { text: "Item", kind: "paragraph" as const },
      { text: "", kind: "listItem" as const, number: "(bullet)" },
    ],
  };
  const [value] = paragraphs(["Value"]);
  assert.ok(value);
  const literalDash = {
    ...cell,
    text: "Item\n-",
    cellParagraphs: paragraphs(["Item", "-"]),
  };
  for (const markdown of [
    "| Item<br>- | Value |\n| --- | --- |",
    "<table><tr><td>Item<br>-</td><td>Value</td></tr></table>",
  ]) {
    assert.deepEqual(
      markdownViews(markdown, [cell, value]),
      paragraphs(["Item\n", "Value"]),
    );
    assert.notDeepEqual(
      markdownViews(markdown.replace("<br>-", ""), [cell, value]),
      paragraphs(["Item\n", "Value"]),
    );
    assert.deepEqual(
      markdownViews(markdown, [literalDash, value]),
      paragraphs(["Item\n-", "Value"]),
    );
  }
});

test("a list label with words reads as the item's label", () => {
  for (const number of ["Box 1.", "Article I."]) {
    const item = [{ text: "Scope", kind: "listItem", number }] as const;
    assert.deepEqual(markdownViews(`**${number}** Scope`, item), item, number);
  }
});
