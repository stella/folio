/**
 * In every story a field whose result is settled when the story is measured
 * lies where its result lies as plain runs: same lines, same heights. A field
 * that shows each page's own text keeps its one line.
 */
import { panic } from "better-result";
import { beforeEach, describe, expect, test } from "bun:test";

import { itemAt } from "../../../../test/itemAt";
import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type {
  DisplayHitRegion,
  DisplayModelRange,
  DisplayPrimitive,
} from "../display-list/types";
import { layoutDocxHeadless } from "../headless-layout";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import { buildRawPackage, SECTION, WORD_STYLES } from "./documentShapes";

beforeEach(() => installFixedWidthProvider());

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const RESULT =
  "The quick brown fox jumps over the lazy dog and runs along the river bank " +
  "until the evening, when it returns to the edge of the quiet wood again.";

const textRun = (text: string, rPr = "") =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const fieldRuns = (instruction: string, result: string) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  `${result}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

/** What stands between the two marker words, as a field or as plain runs. */
type Content = { field: string; plain: string };
const fixedField = (instruction: string, rPr = ""): Content => ({
  field: fieldRuns(instruction, textRun(RESULT, rPr)),
  plain: textRun(RESULT, rPr),
});
const within = (
  { field, plain }: Content,
  [open, close]: [string, string],
): Content => ({
  field: `${open}${field}${close}`,
  plain: `${open}${plain}${close}`,
});

const paragraph = (content: string, pPr = "") =>
  `<w:p><w:pPr>${pPr}</w:pPr>${textRun("Before ")}${content}${textRun(" after.")}</w:p>`;

const notePart = (content: string) =>
  `<w:footnotes xmlns:w="${W_NS}">` +
  '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
  '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
  `<w:footnote w:id="1">${paragraph(content)}</w:footnote></w:footnotes>`;

const textBox = (content: string) =>
  '<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="1828800" cy="1828800"/><wp:docPr id="2" name="Box"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  `<wps:txbx><w:txbxContent>${paragraph(content)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
  "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>";

const cell = (content: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(content)}</w:tc></w:tr></w:tbl><w:p/>`;

const STORIES = {
  body: (content) => ({ body: paragraph(content) + SECTION() }),
  cell: (content) => ({ body: cell(content) + SECTION() }),
  textBox: (content) => ({ body: textBox(content) + SECTION() }),
  header: (content) => furniture("header", content),
  footer: (content) => furniture("footer", content),
  footnote: (content) => ({
    body: `<w:p>${textRun("Cited")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>${SECTION()}`,
    parts: [
      {
        path: "word/footnotes.xml",
        contentType: `${WML_CT}.footnotes+xml`,
        relationshipType: "footnotes",
        relationshipId: "rIdNotes",
        body: notePart(content),
      },
    ],
  }),
} as const satisfies Record<
  string,
  (content: string) => Omit<Parameters<typeof buildRawPackage>[0], "styles">
>;

const furniture = (kind: "header" | "footer", content: string) => {
  const root = kind === "header" ? "hdr" : "ftr";
  return {
    body:
      `<w:p>${textRun("Body")}</w:p>` +
      SECTION(`<w:${kind}Reference w:type="default" r:id="rIdStory"/>`),
    parts: [
      {
        path: `word/${kind}1.xml`,
        contentType: `${WML_CT}.${kind}+xml`,
        relationshipType: kind,
        relationshipId: "rIdStory",
        body: `<w:${root} xmlns:w="${W_NS}">${paragraph(content)}</w:${root}>`,
      },
    ],
  };
};

type PaintedLine = { baseline: number; left: number; text: string };

/** The text painted on each line, whatever pieces it is painted in. */
const paintedLines = (primitives: readonly DisplayPrimitive[]) => {
  const pieces: { x: number; baseline: number; text: string }[] = [];
  const collect = (primitive: DisplayPrimitive) => {
    if (primitive.kind === "glyphRun") {
      pieces.push({
        x: primitive.xPx,
        baseline: Math.round(primitive.baselineYPx * 100) / 100,
        text: primitive.text,
      });
    } else if ("children" in primitive) {
      primitive.children.forEach(collect);
    }
  };
  primitives.forEach(collect);
  return [...Map.groupBy(pieces, ({ baseline }) => baseline)]
    .toSorted(([a], [b]) => a - b)
    .map(([baseline, line]): PaintedLine => {
      const sorted = line.toSorted((a, b) => a.x - b.x);
      return {
        baseline,
        left: Math.round(itemAt(sorted, 0).x * 100) / 100,
        text: sorted
          .map(({ text }) => text)
          .join("")
          .trimEnd(),
      };
    });
};

type Story = Omit<Parameters<typeof buildRawPackage>[0], "styles">;

const displayOf = async (story: Story) => {
  const result = await layoutDocxHeadless(
    await buildRawPackage({ styles: WORD_STYLES, ...story }),
  );
  if (result.isErr()) return panic(result.error.message);
  const {
    layout,
    blockLookup,
    documentFeatures,
    furniture: stories,
  } = result.value;
  const list = buildDisplayList({
    layout,
    blockLookup,
    documentFeatures,
    ...stories,
  });
  return { layout, list };
};

const layOut = async (story: keyof typeof STORIES, content: string) =>
  (await displayOf(STORIES[story](content))).list.pages.map(({ primitives }) =>
    paintedLines(primitives),
  );

const storyNames = Object.keys(STORIES) as (keyof typeof STORIES)[];

test.each(storyNames)("a wrapped field in the %s", async (story) => {
  const { field, plain } = fixedField("REF Target");
  const pages = await layOut(story, field);
  expect(pages).toEqual(await layOut(story, plain));
  expect(itemAt(pages, 0).length).toBeGreaterThan(1);
});

test("each piece of a field marks its own part of the result", async () => {
  const { list } = await displayOf(
    STORIES.body(fixedField("REF Target").field),
  );
  const marked: string[] = [];
  for (const primitive of itemAt(list.pages, 0).primitives) {
    if (primitive.kind !== "glyphRun") continue;
    const from = primitive.decorationRange?.textOffset;
    if (from === undefined) continue;
    expect(RESULT.startsWith(primitive.text, from)).toBe(true);
    marked.push(primitive.text);
  }
  expect(marked.join(" ").replaceAll(/ +/gu, " ")).toBe(RESULT);
});

const CONTENTS: [string, Content][] = [
  ["a style reference, which keeps its result", fixedField("STYLEREF Title")],
  ["a right-to-left result", fixedField("REF Target", "<w:rtl/>")],
  ["a larger result", fixedField("REF Target", '<w:sz w:val="40"/>')],
  [
    "a field in a hyperlink",
    within(fixedField("REF Target"), [
      '<w:hyperlink w:anchor="Target">',
      "</w:hyperlink>",
    ]),
  ],
  [
    "an inserted field",
    within(fixedField("REF Target"), [
      '<w:ins w:id="7" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">',
      "</w:ins>",
    ]),
  ],
  [
    "a field in a field",
    {
      field: fieldRuns("QUOTE", fieldRuns("REF Target", textRun(RESULT))),
      plain: textRun(RESULT),
    },
  ],
];

describe.each(["body", "footnote"] as const)("in the %s", (story) => {
  test.each(CONTENTS)("%s", async (_name, { field, plain }) => {
    expect(await layOut(story, field)).toEqual(await layOut(story, plain));
  });
});

test.each(["both", "center", "right"])(
  "on lines aligned %s",
  async (alignment) => {
    const { field, plain } = fixedField("REF Target");
    const aligned = (content: string) =>
      `${textRun("x")}</w:p>${paragraph(content, `<w:jc w:val="${alignment}"/>`)}<w:p>`;
    expect(await layOut("body", aligned(field))).toEqual(
      await layOut("body", aligned(plain)),
    );
  },
);

const EDGE_CONTENTS: [string, [string, string]][] = [
  ["plain", ["", ""]],
  [
    "an inserted",
    [
      '<w:ins w:id="7" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">',
      "</w:ins>",
    ],
  ],
  ["a linked", ['<w:hyperlink w:anchor="Target">', "</w:hyperlink>"]],
  [
    "a commented",
    ['<w:commentRangeStart w:id="3"/>', '<w:commentRangeEnd w:id="3"/>'],
  ],
];

test.each(
  EDGE_CONTENTS.flatMap(([name, wrapper]) =>
    ["right", "center", "both"].map((jc) => ({ name, wrapper, jc })),
  ),
)(
  "$name result whose space ends a line, aligned $jc",
  async ({ wrapper, jc }) => {
    // The words before it move the break over the space after it.
    const aligned = (wrapped: string) =>
      Array.from(
        { length: 60 },
        (_, index) =>
          `<w:p><w:pPr><w:jc w:val="${jc}"/></w:pPr>${textRun(`${"i".repeat(index + 1)} ${"word ".repeat(13)}`)}` +
          `${wrapped}${textRun("and after it more words")}</w:p>`,
      ).join("");
    const pagesOf = async (content: string) =>
      (await displayOf({ body: aligned(content) + SECTION() })).list.pages.map(
        ({ primitives }) => [
          paintedLines(primitives),
          new Map(
            primitives.flatMap((primitive) =>
              primitive.kind === "glyphRun" && primitive.text.trim() !== ""
                ? [
                    [
                      Math.round(primitive.baselineYPx),
                      primitive.adjustments?.wordSpacingPx.toFixed(3),
                    ] as const,
                  ]
                : [],
            ),
          ),
        ],
      );
    const result = textRun("foo one two three four ");
    const { field, plain } = within(
      { field: fieldRuns("REF Target", result), plain: result },
      wrapper,
    );
    expect(await pagesOf(field)).toEqual(await pagesOf(plain));
  },
);

test("a line of nothing but a field is the field's for a click", async () => {
  const { list } = await displayOf(
    STORIES.cell(fixedField("REF Target").field),
  );
  const ranges: (DisplayModelRange | undefined)[] = [];
  const collect = ({ kind, model, children }: DisplayHitRegion): void => {
    if (kind === "line") ranges.push(model?.pmRange);
    children.forEach(collect);
  };
  itemAt(list.pages, 0).regions.forEach(collect);
  const [first, ...others] = ranges;
  if (first === undefined) panic("The first line has its range.");
  const field = { ...first, start: first.start + "Before ".length };
  expect(others.slice(0, 2)).toEqual([field, field]);
});

const MORE_CONTENTS: [string, Content][] = [
  ["small capitals", fixedField("REF Target", "<w:smallCaps/>")],
  ["capitals", fixedField("REF Target", "<w:caps/>")],
  [
    "a deleted field",
    {
      field:
        '<w:del w:id="7" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">' +
        fieldRuns("REF Target", textRun(RESULT))
          .replaceAll("w:instrText", "w:delInstrText")
          .replaceAll("<w:t ", "<w:delText ")
          .replaceAll("</w:t>", "</w:delText>") +
        "</w:del>",
      plain:
        '<w:del w:id="7" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">' +
        textRun(RESULT)
          .replaceAll("<w:t ", "<w:delText ")
          .replaceAll("</w:t>", "</w:delText>") +
        "</w:del>",
    },
  ],
  [
    "a result with a line break",
    {
      field: fieldRuns(
        "REF Target",
        `${textRun("one")}<w:r><w:br/></w:r>${textRun(RESULT)}`,
      ),
      plain: `${textRun("one")}<w:r><w:br/></w:r>${textRun(RESULT)}`,
    },
  ],
];

test.each(MORE_CONTENTS)("%s", async (_name, { field, plain }) => {
  expect(await layOut("body", field)).toEqual(await layOut("body", plain));
});

test.each(storyNames)(
  "a hidden field in the %s stays hidden",
  async (story) => {
    const { field, plain } = fixedField("REF Target", "<w:vanish/>");
    const pages = await layOut(story, field);
    expect(pages).toEqual(await layOut(story, plain));
    expect(JSON.stringify(pages)).not.toContain("quick");
  },
);

test.each(storyNames)(
  "the hidden part of a field in the %s breaks no line",
  async (story) => {
    const half = RESULT.indexOf(" ", RESULT.length / 2) + 1;
    const [first, second] = [RESULT.slice(0, half), RESULT.slice(half)];
    const pages = await layOut(
      story,
      fieldRuns(
        "REF Target",
        textRun(first) +
          textRun(`hidden ${RESULT} `, "<w:vanish/>") +
          textRun(second),
      ),
    );
    expect(pages).toEqual(
      await layOut(story, textRun(first) + textRun(second)),
    );
    expect(itemAt(pages, 0).length).toBeGreaterThan(1);
  },
);

test.each(["right", "decimal"])("after a %s tab", async (stop) => {
  const tabbed = (content: string) =>
    `${textRun("x")}</w:p><w:p><w:pPr><w:tabs><w:tab w:val="${stop}" w:pos="6000"/></w:tabs></w:pPr>` +
    `<w:r><w:tab/></w:r>${content}</w:p><w:p>`;
  const { field, plain } = fixedField("REF Target");
  expect(await layOut("body", tabbed(field))).toEqual(
    await layOut("body", tabbed(plain)),
  );
});

test("in a header row that each page repeats", async () => {
  const table = (content: string) =>
    '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(content)}</w:tc></w:tr>` +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph(textRun("Row"))}</w:tc></w:tr>`.repeat(
      70,
    ) +
    "</w:tbl><w:p/>";
  const { field, plain } = fixedField("REF Target");
  const pagesOf = async (content: string) =>
    (await displayOf({ body: table(content) + SECTION() })).list.pages.map(
      ({ primitives }) => paintedLines(primitives),
    );
  const pages = await pagesOf(field);
  expect(pages.length).toBeGreaterThan(1);
  expect(pages).toEqual(await pagesOf(plain));
});

test.each(["header", "footer"] as const)(
  "a page-dependent field in the %s stays on one line",
  async (story) => {
    const heading = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${textRun(RESULT)}</w:p>`;
    const source = STORIES[story](
      fieldRuns('STYLEREF "heading 1"', textRun("cached")),
    );
    const { list } = await displayOf({
      ...source,
      body: heading + source.body,
    });
    const shown = paintedLines(itemAt(list.pages, 0).primitives);
    expect(shown.some(({ text }) => text.includes(RESULT))).toBe(true);
  },
);
