/**
 * `w:vanish` hides the saved result of a field as it hides text: the page
 * shows what it would show with the result's runs in the field's place.
 */
import { panic } from "better-result";
import { beforeEach, describe, expect, test } from "bun:test";

import { buildDisplayList } from "../display-list/build/buildDisplayList";
import type { DisplayPrimitive } from "../display-list/types";
import { layoutDocxHeadless } from "../headless-layout";
import { installFixedWidthProvider } from "../layout-engine/measure/__tests__/fixedWidthProvider";
import { buildRawPackage, SECTION, WORD_STYLES } from "./documentShapes";

beforeEach(() => installFixedWidthProvider());

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const WML_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";

const HIDDEN = "<w:vanish/>";
const SHOWN = '<w:vanish w:val="0"/>';
const BY_STYLE = '<w:rStyle w:val="Unseen"/>';
const STYLES = WORD_STYLES.replace(
  "</w:styles>",
  '<w:style w:type="character" w:styleId="Unseen"><w:name w:val="Unseen"/><w:rPr><w:vanish/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="UnseenText"><w:name w:val="Unseen Text"/><w:rPr><w:vanish/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Topic"><w:name w:val="Topic"/></w:style>' +
    "</w:styles>",
);

const run = (text: string, rPr = "") =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const fieldChar = (type: string, rPr: string) =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:fldChar w:fldCharType="${type}"/></w:r>`;
const field = (instruction: string, result: string, rPr = "") =>
  fieldChar("begin", rPr) +
  `<w:r><w:rPr>${rPr}</w:rPr><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  `${fieldChar("separate", rPr)}${result}${fieldChar("end", rPr)}`;
const paragraph = (content: string, pPr = "") =>
  `<w:p><w:pPr>${pPr}</w:pPr>${run("A", SHOWN)}${content}${run("Z", SHOWN)}</w:p>`;

type Story = Omit<Parameters<typeof buildRawPackage>[0], "styles">;

/** Every piece of text each page shows, with its place. */
const pagesOf = async (story: Story) => {
  const result = await layoutDocxHeadless(
    await buildRawPackage({ styles: STYLES, ...story }),
  );
  if (result.isErr()) return panic(result.error.message);
  const { layout, blockLookup, documentFeatures, furniture } = result.value;
  const list = buildDisplayList({
    layout,
    blockLookup,
    documentFeatures,
    ...furniture,
  });
  return list.pages.map(({ primitives }) => {
    const shown: { text: string; x: number; y: number }[] = [];
    const visit = (primitive: DisplayPrimitive): void => {
      if (primitive.kind === "glyphRun") {
        const { text, xPx: x, baselineYPx: y } = primitive;
        shown.push({ text, x, y });
      }
      if ("children" in primitive) primitive.children.forEach(visit);
    };
    primitives.forEach(visit);
    return shown;
  });
};

const textOf = async (story: Story) =>
  (await pagesOf(story)).flatMap((page) => page.map(({ text }) => text));

const body = (content: string, pPr = ""): Story => ({
  body: paragraph(content, pPr) + SECTION(),
});

const part = (name: string, type: string, xml: string) => ({
  path: `word/${name}.xml`,
  contentType: `${WML_CT}.${type}+xml`,
  relationshipType: type,
  relationshipId: "rIdStory",
  body: xml,
});

const header = (content: string, mainText = run("Body")): Story => ({
  body:
    `<w:p><w:pPr><w:pStyle w:val="Topic"/></w:pPr>${mainText}</w:p>` +
    SECTION('<w:headerReference w:type="default" r:id="rIdStory"/>'),
  parts: [
    part(
      "header1",
      "header",
      `<w:hdr xmlns:w="${W_NS}">${paragraph(content)}</w:hdr>`,
    ),
  ],
});

const STORIES = {
  body,
  header,
  footnote: (content) => ({
    body: `<w:p>${run("Cited")}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>${SECTION()}`,
    parts: [
      part(
        "footnotes",
        "footnotes",
        `<w:footnotes xmlns:w="${W_NS}"><w:footnote w:id="1">${paragraph(content)}</w:footnote></w:footnotes>`,
      ),
    ],
  }),
  cell: (content) => ({
    body:
      '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      `<w:tr><w:tc><w:tcPr/>${paragraph(content)}</w:tc></w:tr></w:tbl><w:p/>${SECTION()}`,
  }),
} as const satisfies Record<string, (content: string) => Story>;

describe("a hidden result shows as little as hidden text", () => {
  const plain = run("unseen", HIDDEN);
  const WHOLE: [string, string][] = [
    ["the whole field hidden", field("REF Mark", plain, HIDDEN)],
    ["only its result hidden", field("REF Mark", plain)],
    ["hidden by a style", field("REF Mark", run("unseen", BY_STYLE))],
    [
      "a field in a field",
      field("IF a", field("REF Mark", plain, HIDDEN), HIDDEN),
    ],
    [
      "a simple field",
      `<w:fldSimple w:instr=" REF Mark ">${plain}</w:fldSimple>`,
    ],
  ];
  for (const [story, place] of Object.entries(STORIES)) {
    test.each(WHOLE)(`${story}: %s`, async (_, content) => {
      expect(await pagesOf(place(content))).toEqual(
        await pagesOf(place(plain)),
      );
    });
    test(`${story}: a page number`, async () => {
      const shown = await textOf(
        place(field("PAGE", run("7", HIDDEN), HIDDEN)),
      );
      expect(shown).toEqual(await textOf(place(run("7", HIDDEN))));
    });
  }

  test("hidden by the paragraph's style", async () => {
    const pPr = '<w:pStyle w:val="UnseenText"/>';
    expect(await textOf(body(field("REF Mark", run("unseen")), pPr))).toEqual([
      "A",
      "Z",
    ]);
  });

  test("a paragraph of nothing else takes no room", async () => {
    const pages = async (content: string) =>
      pagesOf({
        body:
          `<w:p>${run("x")}</w:p>` +
          `<w:p><w:pPr><w:rPr>${HIDDEN}</w:rPr></w:pPr>${content}</w:p>`.repeat(
            80,
          ) +
          `<w:p>${run("y")}</w:p>${SECTION()}`,
      });
    const hidden = await pages(field("REF Mark", plain, HIDDEN));
    expect(hidden).toHaveLength(1);
    expect(hidden).toEqual(await pages(plain));
  });
});

describe("a result hidden in part shows the rest", () => {
  test.each([
    ["its start", run("unseen", HIDDEN) + run("seen")],
    ["its end", run("seen") + run("unseen", HIDDEN)],
    ["a field in it", field("REF Inner", run("unseen", HIDDEN)) + run("seen")],
    ["a run its style hides", run("unseen", BY_STYLE) + run("seen")],
  ])("%s", async (_, result) => {
    expect(await textOf(body(field("IF a", result)))).toEqual([
      "A",
      "seen",
      "Z",
    ]);
  });

  test("before a line break", async () => {
    const result = `${run("unseen", HIDDEN)}<w:r><w:br/></w:r>${run("seen")}`;
    expect(await pagesOf(body(field("IF a", result)))).toEqual(
      await pagesOf(body(result)),
    );
  });

  test("a reference whose bookmark repeats the saved text", async () => {
    const shown = await textOf({
      body:
        `<w:p><w:bookmarkStart w:id="1" w:name="Mark"/>${run("seenunseen")}<w:bookmarkEnd w:id="1"/></w:p>` +
        paragraph(field("REF Mark", run("seen") + run("unseen", HIDDEN))) +
        SECTION(),
    });
    expect(shown).toEqual(["seenunseen", "A", "seen", "Z"]);
  });

  test("a page number takes the page's value", async () => {
    const number = run("7") + run("8", HIDDEN);
    expect(await textOf(header(field("PAGE", number)))).toContain("1");
  });
});

test("a running heading leaves out a hidden field", async () => {
  const heading =
    run("Topic") + field("REF Mark", run("unseen", HIDDEN), HIDDEN);
  const shown = await textOf(
    header(field("STYLEREF Topic", run("old")), heading),
  );
  expect(shown.toSorted()).toEqual(["A", "Topic", "Topic", "Z"]);
});

test.each([
  ["a shown result", field("REF Mark", run("seen"))],
  ["a result under hidden code", field("REF Mark", run("seen"), HIDDEN)],
  [
    "a result that turns its style's hiding off",
    field("REF Mark", run("seen", BY_STYLE + SHOWN)),
  ],
])("%s stays", async (_, content) => {
  expect(await pagesOf(body(content))).toEqual(
    await pagesOf(body(run("seen"))),
  );
});
