import { expect, type Locator, type Page, test } from "@playwright/test";

import type {
  Paragraph,
  ShapeFill,
  Table,
} from "../../packages/core/src/types/document";
import { pixelsToEmu } from "../../packages/core/src/utils/units";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const BODY_TEXT = "Alpha beta";
const BOX_TEXT = "Inside";
const SHADING = "C6E0B4";
/** WCAG AA for body text. */
const READABLE_CONTRAST = 4.5;

const FILLS = {
  solid: { type: "solid", color: { rgb: "FFF2CC" } },
  gradient: {
    type: "gradient",
    gradient: {
      type: "linear",
      angle: 90,
      stops: [
        { position: 0, color: { rgb: "FFFFFF" } },
        { position: 100_000, color: { rgb: "DCE6F2" } },
      ],
    },
  },
} as const satisfies Record<string, ShapeFill>;

const paragraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

type BoxOptions = {
  height?: number;
  lines?: number;
  /** Where the box starts, from the paragraph that holds it. */
  top?: number;
  host?: Paragraph;
  text?: () => Paragraph;
  textLeft?: number;
};

/** Three short paragraphs over a box whose own text starts right of theirs. */
const paragraphsOverBox = (
  fill: ShapeFill,
  {
    height = 70,
    lines = 1,
    top = 0,
    host = paragraph(BODY_TEXT),
    text = () => paragraph(BOX_TEXT),
    textLeft = 200,
  }: BoxOptions = {},
): Paragraph[] => {
  host.content.push({
    type: "run",
    content: [
      {
        type: "shape",
        shape: {
          type: "shape",
          shapeType: "textBox",
          id: "41",
          size: { width: pixelsToEmu(320), height: pixelsToEmu(height) },
          fill,
          wrap: { type: "behind" },
          position: {
            horizontal: { relativeTo: "column", posOffset: 0 },
            vertical: {
              relativeTo: "paragraph",
              posOffset: pixelsToEmu(top),
            },
          },
          textBody: {
            margins: {
              left: pixelsToEmu(textLeft),
              top: pixelsToEmu(4),
              right: 0,
              bottom: 0,
            },
            content: Array.from({ length: lines }, text),
          },
        },
      },
    ],
  });
  return [host, paragraph("x"), paragraph("y")];
};

/** The box that the first paragraph of `blocks` holds. */
const boxOf = ([host]: Paragraph[]) => {
  const shape = host?.content
    .flatMap((item) => (item.type === "run" ? item.content : []))
    .find((item) => item.type === "shape")?.shape;
  if (!shape?.textBody) throw new TypeError("Missing box");
  return shape;
};

const oneCell = (content: Paragraph[]): Table => ({
  type: "table",
  columnWidths: [4500],
  rows: [{ type: "tableRow", cells: [{ type: "tableCell", content }] }],
});

const PLACES = {
  body: (fill) => paragraphsOverBox(fill),
  cell: (fill) => [
    {
      type: "table",
      columnWidths: [7200],
      rows: [
        {
          type: "tableRow",
          cells: [{ type: "tableCell", content: paragraphsOverBox(fill) }],
        },
      ],
    },
    paragraph("After"),
  ],
} as const satisfies Record<string, (fill: ShapeFill) => (Paragraph | Table)[]>;

type OpenOptions = {
  page: Page;
  renderer: (typeof RENDERERS)[number];
  content: (Paragraph | Table)[];
  header?: Paragraph[];
  endnote?: Paragraph[];
};

const RENDERERS = ["legacy", "display-list"] as const;

const open = async ({
  page,
  renderer,
  content,
  header,
  endnote,
}: OpenOptions) => {
  await page.goto(
    `/?session=canonical&file=sample.docx&pageRenderer=${renderer}`,
  );
  await page.waitForSelector(".layout-page");
  await page.evaluate(
    ({ blocks, headerBlocks, noteBlocks }) => {
      const editor = globalThis.__folioPlayground?.getEditorRef();
      const source = editor?.getDocument();
      if (!editor || !source) throw new TypeError("Missing editor");
      return editor.loadDocument({
        ...source,
        package: {
          ...source.package,
          document: {
            ...source.package.document,
            content: blocks,
            ...(headerBlocks && {
              finalSectionProperties: {
                ...source.package.document.finalSectionProperties,
                titlePg: false,
                headerReferences: [{ type: "default", rId: "rIdBoxHeader" }],
              },
            }),
          },
          ...(noteBlocks && {
            endnotes: [{ type: "endnote", id: 1, content: noteBlocks }],
          }),
          ...(headerBlocks && {
            headers: new Map([
              [
                "rIdBoxHeader",
                {
                  type: "header",
                  hdrFtrType: "default",
                  content: headerBlocks,
                },
              ],
            ]),
          }),
        },
      });
    },
    { blocks: content, headerBlocks: header, noteBlocks: endnote },
  );
  const body = page.getByText(BODY_TEXT).last();
  const box = page.getByText(BOX_TEXT).last();
  await expect(body).toBeVisible();
  await expect(box).toBeVisible();
  return { body, box };
};

for (const renderer of RENDERERS) {
  for (const place of ["body", "cell"] as const) {
    test(`${renderer}: text in a ${place} paints over a box behind it, and both take a click`, async ({
      page,
    }) => {
      const { body, box } = await open({
        page,
        renderer,
        content: PLACES[place](FILLS.solid),
      });
      const stack = await body.evaluate((text) => {
        const { left, top, width, height } = text.getBoundingClientRect();
        return document
          .elementsFromPoint(left + width / 2, top + height / 2)
          .map((element) =>
            element === text
              ? "text"
              : element.matches(".layout-textbox")
                ? "box"
                : "",
          )
          .filter(Boolean);
      });
      expect(stack).toEqual(["text", "box"]);

      // A body line lies over the box's words, so press the point itself.
      const words = await box.boundingBox();
      if (!words) throw new TypeError("Missing the text of the box");
      await page.mouse.click(
        words.x + words.width / 2,
        words.y + words.height / 2,
      );
      await page.keyboard.type("Q");
      await expect(page.getByText(/In.*Q.*de/u).last()).toBeVisible();
      await expect(body).toHaveText(BODY_TEXT);

      await body.dblclick({ position: { x: 5, y: 8 } });
      await page.keyboard.type("Omega");
      await expect(page.getByText("Omega beta").last()).toBeVisible();
    });
  }
}

for (const renderer of RENDERERS) {
  test(`${renderer}: an empty part of a body line over a header box keeps the caret in the body`, async ({
    page,
  }) => {
    const { box, body } = await open({
      page,
      renderer,
      // Text below, where a position taken from the header would land.
      content: [paragraph(BODY_TEXT), paragraph("Below ".repeat(60))],
      header: paragraphsOverBox(FILLS.solid, { height: 400, lines: 15 }),
    });
    const words = await box.boundingBox();
    const line = await body.boundingBox();
    if (!words || !line) throw new TypeError("Missing painted text");
    const point = {
      x: words.x + words.width / 2,
      y: line.y + line.height / 2,
    };
    const stories = await page.evaluate(
      ({ x, y }) =>
        document
          .elementsFromPoint(x, y)
          .filter((element) => element.matches(".layout-line"))
          .map((element) =>
            element.closest(".layout-page-content") ? "body" : "header",
          ),
      point,
    );
    expect(stories).toEqual(["body", "header"]);
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type("Q");
    await expect(page.getByText(`${BODY_TEXT}Q`).last()).toBeVisible();
  });
}

const link = (text: string, href: string): Paragraph => ({
  type: "paragraph",
  content: [
    {
      type: "hyperlink",
      href,
      children: [{ type: "run", content: [{ type: "text", text }] }],
    },
  ],
});

/** A point in the empty part of `line` that lies on the words of a box. */
const pointOverBoxWords = async (page: Page, line: Locator) => {
  const [words, over] = await Promise.all([
    page.getByText(BOX_TEXT).last().boundingBox(),
    line.boundingBox(),
  ]);
  if (!words || !over) throw new TypeError("Missing painted text");
  const point = await page.evaluate(
    ({ x, top, height }) => {
      for (let y = top; y < top + height; y += 1) {
        const [above, ...below] = document
          .elementsFromPoint(x, y)
          .filter((element) => element.matches(".layout-line, span"));
        if (
          above?.matches(".layout-line") === true &&
          !above.closest(".layout-textbox") &&
          below[0]?.matches(".layout-textbox span") === true
        )
          return { x, y };
      }
      return null;
    },
    { x: words.x + words.width / 2, top: over.y, height: over.height },
  );
  if (!point) throw new TypeError("The line is not over the box's words");
  return point;
};

const notedParagraph = (text: string): Paragraph => {
  const noted = paragraph(text);
  noted.content.push({
    type: "run",
    content: [{ type: "endnoteRef", id: 1 }],
  });
  return noted;
};

for (const renderer of RENDERERS) {
  test(`${renderer}: a link over a link of a box behind it is the one that opens`, async ({
    page,
  }) => {
    const { body } = await open({
      page,
      renderer,
      content: paragraphsOverBox(FILLS.solid, {
        host: link(BODY_TEXT, "https://example.test/above"),
        text: () => link(BOX_TEXT, "https://example.test/behind"),
        textLeft: 0,
      }),
    });
    const hrefs = await body.evaluate((text) => {
      const { left, top, height } = text.getBoundingClientRect();
      return document
        .elementsFromPoint(left + 8, top + height / 2)
        .flatMap((element) => element.closest("a")?.getAttribute("href") ?? []);
    });
    expect([...new Set(hrefs)]).toEqual([
      "https://example.test/above",
      "https://example.test/behind",
    ]);
  });

  test(`${renderer}: an empty part of a body line over an endnote's box keeps the caret in the body`, async ({
    page,
  }) => {
    const { body } = await open({
      page,
      renderer,
      content: [notedParagraph(BODY_TEXT), paragraph("Below ".repeat(60))],
      endnote: paragraphsOverBox(FILLS.solid, {
        host: paragraph("Note"),
        height: 400,
        lines: 20,
        top: -200,
      }),
    });
    const point = await pointOverBoxWords(page, body);
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type("Q");
    await expect(page.locator(".layout-page-content")).toContainText(
      /Alpha beta\S?Q/u,
    );
  });

  test(`${renderer}: an empty part of an endnote's line over a body box leaves the box alone`, async ({
    page,
  }) => {
    await open({
      page,
      renderer,
      content: [
        ...paragraphsOverBox(FILLS.solid, { height: 400, lines: 20 }),
        notedParagraph("End"),
      ],
      endnote: [paragraph("Note")],
    });
    const point = await pointOverBoxWords(
      page,
      page.getByText("Note", { exact: true }).last(),
    );
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type("Q");
    await expect(page.locator(".layout-page-content")).toContainText("Q");
    await expect(page.locator(".layout-textbox")).toHaveText(
      BOX_TEXT.repeat(20),
    );
  });

  for (const [name, text, fill] of [
    ["blank paragraphs", "", (lines: Paragraph[]) => lines],
    ["a table", "Cell", (lines: Paragraph[]) => [oneCell(lines)]],
  ] as const) {
    test(`${renderer}: an endnote's line over ${name} of a body box leaves the box alone`, async ({
      page,
    }) => {
      const blocks = paragraphsOverBox(FILLS.solid, {
        height: 400,
        textLeft: 0,
      });
      boxOf(blocks).textBody = {
        margins: { left: 0, top: 0, right: 0, bottom: 0 },
        content: [
          paragraph(BOX_TEXT),
          ...fill(Array.from({ length: 18 }, () => paragraph(text))),
        ],
      };
      await open({
        page,
        renderer,
        content: [...blocks, notedParagraph("End")],
        endnote: [paragraph("Note")],
      });
      const box = page.locator(".layout-textbox");
      const before = await box.innerText();
      const line = await page
        .getByText("Note", { exact: true })
        .last()
        .boundingBox();
      const edges = await box.boundingBox();
      if (!line || !edges) throw new TypeError("Missing painted text");
      const point = await page.evaluate(
        ({ left, right, top, bottom, selector }) => {
          for (let y = top; y < bottom; y += 1)
            for (let x = left; x < right; x += 2) {
              const hits = document.elementsFromPoint(x, y);
              const first = hits.find((hit) => hit.matches(".layout-line"));
              if (
                first?.closest("[data-note-kind]") &&
                hits.some((hit) => hit.matches(selector))
              )
                return { x, y };
            }
          return null;
        },
        {
          left: edges.x,
          right: edges.x + 40,
          top: line.y,
          bottom: line.y + line.height,
          selector: `.layout-textbox ${text === "" ? ".layout-empty-run" : ".layout-table-cell"}`,
        },
      );
      if (!point) throw new TypeError("The note is not over the box's content");
      await page.mouse.click(point.x, point.y);
      await page.keyboard.type("Q");
      await expect(page.locator(".layout-page-content")).toContainText("Q");
      expect(await box.innerText()).toBe(before);
    });
  }

  test(`${renderer}: a blank line of a box behind a body line takes the click`, async ({
    page,
  }) => {
    const blocks = paragraphsOverBox(FILLS.solid);
    boxOf(blocks).textBody = {
      margins: { left: pixelsToEmu(200), top: 0, right: 0, bottom: 0 },
      content: [paragraph(""), paragraph(BOX_TEXT)],
    };
    await open({ page, renderer, content: blocks });
    const blank = await page
      .locator(".layout-textbox .layout-empty-run")
      .first()
      .boundingBox();
    if (!blank) throw new TypeError("Missing the blank line");
    const point = { x: blank.x + 1, y: blank.y + blank.height / 2 };
    const first = await page.evaluate(
      ({ x, y }) =>
        document
          .elementsFromPoint(x, y)
          .find((element) => element.matches(".layout-line"))
          ?.closest(".layout-textbox") === null,
      point,
    );
    expect(first).toBe(true);
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type("Q");
    await expect(page.locator(".layout-textbox")).toHaveText(`Q${BOX_TEXT}`);
  });

  test(`${renderer}: a box that another box covers does not take the click`, async ({
    page,
  }) => {
    const blocks = paragraphsOverBox(FILLS.solid);
    const [cover] = paragraphsOverBox(FILLS.solid, {
      text: () => paragraph("Cover"),
      textLeft: 0,
    });
    const run = cover?.content.at(-1);
    if (!run) throw new TypeError("Missing cover");
    boxOf(cover ? [cover] : []).id = "42";
    blocks[0]?.content.push(run);
    const { body } = await open({ page, renderer, content: blocks });
    const words = await page.getByText(BOX_TEXT).last().boundingBox();
    if (!words) throw new TypeError("Missing the covered words");
    const point = {
      x: words.x + words.width / 2,
      y: words.y + words.height / 2,
    };
    const stack = await page.evaluate(
      ({ x, y }) =>
        document
          .elementsFromPoint(x, y)
          .filter((element) => element.matches(".layout-textbox"))
          .map((element) => element.textContent),
      point,
    );
    expect(stack).toEqual(["Cover", BOX_TEXT]);
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type("Q");
    await expect(body).toHaveText(`${BODY_TEXT}Q`);
  });

  for (const wrap of ["inFront", "behind"] as const) {
    test(`${renderer}: a box behind the text of a table inside a box ${wrap} takes a click`, async ({
      page,
    }) => {
      const [host] = paragraphsOverBox(FILLS.solid, { height: 200 });
      if (!host) throw new TypeError("Missing host");
      const shape = boxOf([host]);
      shape.wrap = { type: wrap };
      shape.textBody = { content: [...PLACES.cell(FILLS.solid)] };
      const { box } = await open({
        page,
        renderer,
        content: [host, paragraph("After")],
      });
      const stack = await box.evaluate((text) => {
        const { left, top, width, height } = text.getBoundingClientRect();
        const inner = text.closest(".layout-textbox");
        const outer = inner?.parentElement?.closest(".layout-textbox");
        return document
          .elementsFromPoint(left + width / 2, top + height / 2)
          .flatMap((element) =>
            element === inner ? ["inner"] : element === outer ? ["outer"] : [],
          );
      });
      expect(stack).toEqual(["inner", "outer"]);
      const words = await box.boundingBox();
      if (!words) throw new TypeError("Missing the text of the box");
      const isUnderBody = await page.evaluate(
        ({ x, y }) =>
          document
            .elementsFromPoint(x, y)
            .find((element) => element.matches(".layout-line"))
            ?.closest(".layout-textbox") === null,
        { x: words.x + words.width / 2, y: words.y + words.height / 2 },
      );
      expect(isUnderBody).toBe(wrap === "behind");
      await page.mouse.click(
        words.x + words.width / 2,
        words.y + words.height / 2,
      );
      await page.keyboard.type("Q");
      await expect(page.locator(".layout-textbox .layout-textbox")).toHaveText(
        /^In.*Q.*de$/u,
      );
    });
  }
}

/** The box lies under the three shaded kinds of content; `box` names it. */
const shadedOverBox = (): (Paragraph | Table)[] => {
  const [host, ...rest] = paragraphsOverBox(FILLS.solid);
  if (!host) throw new TypeError("Missing host paragraph");
  const shading = { fill: { rgb: SHADING } };
  const shadedTable = (content: Paragraph[]): Table => ({
    type: "table",
    columnWidths: [7200],
    rows: [
      {
        type: "tableRow",
        cells: [{ type: "tableCell", formatting: { shading }, content }],
      },
    ],
  });
  host.formatting = { ...host.formatting, shading };
  return [
    host,
    shadedTable([paragraph("Shaded table")]),
    paragraph("Between"),
    ...rest,
    paragraph("Apart"),
    shadedTable(paragraphsOverBox(FILLS.solid)),
    paragraph("After"),
  ];
};

for (const renderer of RENDERERS) {
  test(`${renderer}: shading covers a box behind the text`, async ({
    page,
  }) => {
    const { body } = await open({ page, renderer, content: shadedOverBox() });
    const shaded = [
      page.locator(".layout-page").getByText(BODY_TEXT).first(),
      page.getByText("Shaded table").last(),
      body,
    ];
    for (const text of shaded) {
      await text.scrollIntoViewIfNeeded();
      const box = await text.boundingBox();
      if (!box) throw new TypeError("Missing painted text");
      // Beside the text, over the box, where only the shading paints.
      const x = Math.round(box.x + 130);
      const y = Math.round(box.y + box.height / 2);
      const shot = await page.screenshot({
        clip: { x, y, width: 1, height: 1 },
      });
      const pixel = await page.evaluate(async (base64) => {
        const image = new Image();
        image.src = `data:image/png;base64,${base64}`;
        await image.decode();
        const context = document.createElement("canvas").getContext("2d");
        context?.drawImage(image, 0, 0);
        return [...(context?.getImageData(0, 0, 1, 1).data ?? [])].slice(0, 3);
      }, shot.toString("base64"));
      expect(pixel).toEqual([0xc6, 0xe0, 0xb4]);
    }
  });
}

for (const [name, fill] of Object.entries(FILLS)) {
  test(`legacy: text over a box with a ${name} fill keeps its light colors and is readable in dark mode`, async ({
    page,
  }) => {
    const { body, box } = await open({
      page,
      renderer: "legacy",
      content: PLACES.body(fill),
    });
    await expect(page.locator(".layout-textbox")).toHaveCSS(
      name === "solid" ? "background-color" : "background-image",
      name === "solid"
        ? "rgb(255, 242, 204)"
        : "linear-gradient(rgb(255, 255, 255) 0%, rgb(220, 230, 242) 100%)",
    );
    await page.evaluate(() => document.documentElement.classList.add("dark"));
    for (const text of [body, box]) {
      const contrast = await text.evaluate((element) => {
        const boxEl = document.querySelector<HTMLElement>(".layout-textbox");
        const context = document
          .createElement("canvas")
          .getContext("2d", { willReadFrequently: true });
        if (!boxEl || !context) throw new TypeError("Missing painted box");
        const luminance = (color: string) => {
          context.fillStyle = color;
          context.fillRect(0, 0, 1, 1);
          const [red = 0, green = 0, blue = 0] = [
            ...context.getImageData(0, 0, 1, 1).data,
          ].map((channel) => {
            const value = channel / 255;
            return value <= 0.039_28
              ? value / 12.92
              : ((value + 0.055) / 1.055) ** 2.4;
          });
          return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
        };
        const { backgroundColor, backgroundImage } = getComputedStyle(boxEl);
        const fills =
          backgroundImage === "none"
            ? [backgroundColor]
            : (backgroundImage.match(
                /(?:rgba?|okl(?:ch|ab)|color)\([^()]*\)/gu,
              ) ?? []);
        const ink = luminance(getComputedStyle(element).color);
        return Math.min(
          ...fills.map((fillColor) => {
            const paper = luminance(fillColor);
            return (
              (Math.max(ink, paper) + 0.05) / (Math.min(ink, paper) + 0.05)
            );
          }),
        );
      });
      expect(contrast).toBeGreaterThanOrEqual(READABLE_CONTRAST);
      expect(contrast).toBeLessThan(Number.POSITIVE_INFINITY);
    }
  });
}
