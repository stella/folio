import { expect, test } from "@playwright/test";

import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import { createEmptyHeaderFooter } from "../../packages/core/src/utils/headerFooter";
import { pixelsToEmu } from "../../packages/core/src/utils/units";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGO4JCICAAK2APtb+CvPAAAAAElFTkSuQmCC";

test("legacy: a picture in a header table paints below overlapping body text", async ({
  page,
}) => {
  const bodyText = "Overlapping body text";
  const source = createEmptyHeaderFooter(
    createEmptyDocument({ initialText: bodyText }),
    "header",
    false,
  );
  const headers = source?.package.headers;
  const header = headers?.values().next().value;
  if (!source || !headers || !header)
    throw new TypeError("Missing header fixture");
  header.content = [
    {
      type: "table",
      columnWidths: [2400],
      rows: [
        {
          type: "tableRow",
          cells: [
            {
              type: "tableCell",
              content: [
                {
                  type: "paragraph",
                  content: [
                    {
                      type: "run",
                      content: [
                        { type: "text", text: "Header cell" },
                        {
                          type: "drawing",
                          image: {
                            type: "image",
                            src: PNG,
                            size: {
                              width: pixelsToEmu(64),
                              height: pixelsToEmu(24),
                            },
                            wrap: { type: "inFront" },
                            anchor: { layoutInCell: true },
                            position: {
                              horizontal: {
                                relativeTo: "column",
                                posOffset: 0,
                              },
                              vertical: {
                                relativeTo: "paragraph",
                                posOffset: 0,
                              },
                            },
                          },
                        },
                      ],
                    },
                  ],
                },
              ],
            },
          ],
        },
      ],
    },
  ];

  await page.goto("/?session=canonical&file=sample.docx&pageRenderer=legacy");
  await page.waitForSelector(".layout-page");
  const { headers: _headers, relationships, ...packageData } = source.package;
  await page.evaluate(
    (document) => {
      const { headerEntries, relationshipEntries, ...rest } = document.package;
      return globalThis.__folioPlayground?.getEditorRef()?.loadDocument({
        ...document,
        package: {
          ...rest,
          headers: new Map(headerEntries),
          relationships: new Map(relationshipEntries),
        },
      });
    },
    {
      ...source,
      package: {
        ...packageData,
        headerEntries: [...headers],
        relationshipEntries: [...(relationships ?? [])],
      },
    },
  );
  const body = page
    .locator(".layout-page-content .layout-run-text", { hasText: bodyText })
    .first();
  await expect(body).toHaveText(bodyText);
  const pictureSelector =
    ".layout-page-header .layout-cell-floating-images-layer img";
  await expect(page.locator(pictureSelector)).toBeVisible();
  await expect(page.locator(pictureSelector)).toHaveJSProperty(
    "naturalWidth",
    1,
  );
  await page.locator(pictureSelector).scrollIntoViewIfNeeded();

  const stack = await body.evaluate((text, selector) => {
    const sheet = text.closest<HTMLElement>(".layout-page");
    const picture = sheet?.querySelector<HTMLElement>(selector);
    if (!sheet || !picture) throw new TypeError("Missing rendered picture");
    const imageRect = picture.getBoundingClientRect();
    const textRect = text.getBoundingClientRect();
    const scale = sheet.getBoundingClientRect().width / sheet.offsetWidth;

    // Place the real painted text over the cell's float to isolate stacking
    // from the document's header clearance and pagination.
    text.style.position = "relative";
    text.style.left = `${(imageRect.left - textRect.left) / scale}px`;
    text.style.top = `${(imageRect.top - textRect.top) / scale}px`;
    text.style.pointerEvents = "auto";
    picture.style.pointerEvents = "auto";
    const painted = text.getBoundingClientRect();
    const hits = document.elementsFromPoint(
      painted.left + Math.min(painted.width, imageRect.width) / 2,
      painted.top + Math.min(painted.height, imageRect.height) / 2,
    );
    return hits
      .filter((element) => element === text || element === picture)
      .map((element) => (element === text ? "body" : "picture"));
  }, pictureSelector);
  expect(stack).toEqual(["body", "picture"]);
});
