import { expect, type Page, test } from "@playwright/test";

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

const FILLS = {
  solid: { type: "solid", color: { rgb: "FFF2CC" } },
} as const satisfies Record<string, ShapeFill>;

const paragraph = (text: string): Paragraph => ({
  type: "paragraph",
  content: [{ type: "run", content: [{ type: "text", text }] }],
});

/** Three short paragraphs over a box whose own text starts right of theirs. */
const paragraphsOverBox = (
  fill: ShapeFill,
  { height, lines } = { height: 70, lines: 1 },
): Paragraph[] => {
  const host = paragraph(BODY_TEXT);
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
            vertical: { relativeTo: "paragraph", posOffset: 0 },
          },
          textBody: {
            margins: {
              left: pixelsToEmu(200),
              top: pixelsToEmu(4),
              right: 0,
              bottom: 0,
            },
            content: Array.from({ length: lines }, () => paragraph(BOX_TEXT)),
          },
        },
      },
    ],
  });
  return [host, paragraph("x"), paragraph("y")];
};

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
};

const RENDERERS = ["legacy", "display-list"] as const;

const open = async ({ page, renderer, content, header }: OpenOptions) => {
  await page.goto(
    `/?session=canonical&file=sample.docx&pageRenderer=${renderer}`,
  );
  await page.waitForSelector(".layout-page");
  await page.evaluate(
    ({ blocks, headerBlocks }) => {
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
    { blocks: content, headerBlocks: header },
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
