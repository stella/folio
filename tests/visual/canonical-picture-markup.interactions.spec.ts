import { expect, type Locator, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import type {} from "../parity/canonicalBridge";
import { evaluateCanonicalLoad } from "../parity/canonicalLoadEvaluation";
import { PLAYGROUND_PORTS } from "../parity/playgroundHosts";

const adapters = [
  { name: "React", port: PLAYGROUND_PORTS.react },
  { name: "Vue", port: PLAYGROUND_PORTS.vue },
] as const;

const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const PACKAGE = "http://schemas.openxmlformats.org/package/2006";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
/** A 1 x 1 PNG. */
const PNG =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

/** An oval picture with a glow, which the editor's model does not hold. */
const PICTURE = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="952500"/><wp:docPr id="7" name="Picture 7"/><a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="dot.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImage"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:effectLst><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const GLOW = /<a:glow rad="63500">/gu;
const OVAL = /<a:prstGeom prst="ellipse">/gu;

/** The picture in a paragraph of its own, then "TAIL". */
const source = async (): Promise<number[]> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `${HEAD}<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `${HEAD}<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/_rels/document.xml.rels",
    `${HEAD}<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rIdImage" Type="${R}/image" Target="media/dot.png"/></Relationships>`,
  );
  zip.set(
    "word/media/dot.png",
    Uint8Array.from(atob(PNG), (char) => char.charCodeAt(0)),
  );
  zip.set(
    "word/document.xml",
    `${HEAD}<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}"><w:body><w:p>${PICTURE}</w:p><w:p><w:r><w:t>TAIL</w:t></w:r></w:p></w:body></w:document>`,
  );
  return [...new Uint8Array(await zip.generate())];
};

const open = async (page: Page, port: number) => {
  await page.context().grantPermissions(["clipboard-read", "clipboard-write"], {
    origin: `http://localhost:${port}`,
  });
  await page.goto(`http://localhost:${port}/?session=canonical`);
  await page.waitForSelector(".layout-page");
  expect(await evaluateCanonicalLoad(page, await source())).toBe(true);
  await expect(page.locator(".layout-page").first()).toContainText("TAIL");
};

/** Each saved paragraph's markup. */
const savedParagraphs = async (page: Page): Promise<string[]> => {
  const saved = await page.evaluate(
    async () => (await globalThis.__folioCanonical?.save()) ?? null,
  );
  const zip = await ZipArchive.read(Uint8Array.from(saved ?? []).buffer);
  const xml = (await zip.entry("word/document.xml")?.text()) ?? "";
  return [...xml.matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([markup]) => markup);
};

const select = async (page: Page, from: number, to: number) => {
  expect(
    await page.evaluate(
      ([start, end]) => globalThis.__folioCanonical?.select(start, end),
      [from, to] as const,
    ),
  ).toBe(true);
};

type Box = { x: number; y: number; width: number; height: number };

const holds = ({ outer, inner }: { outer: Box; inner: Box }): boolean =>
  inner.x >= outer.x &&
  inner.y >= outer.y &&
  inner.x + inner.width <= outer.x + outer.width &&
  inner.y + inner.height <= outer.y + outer.height;

/** The editor's surface brought into view, the picture and the drop target. */
type DragLocators = Record<"surface" | "picture" | "target", Locator>;

/**
 * The boxes of `picture` and `target` once both lie inside `surface`. The
 * caret anchor translates the editor's host to the painted caret, measured
 * with the surface off screen, and measures again only on the editor's next
 * frame; until then the host sits wherever that translation puts it.
 */
const reachableBoxes = async ({
  surface,
  picture,
  target,
}: DragLocators): Promise<{ from: Box; to: Box }> => {
  const reached: { boxes?: { from: Box; to: Box } } = {};
  await expect
    .poll(async () => {
      const [outer, from, to] = await Promise.all([
        surface.boundingBox(),
        picture.boundingBox(),
        target.boundingBox(),
      ]);
      reached.boxes =
        outer &&
        from &&
        to &&
        holds({ outer, inner: from }) &&
        holds({ outer, inner: to })
          ? { from, to }
          : undefined;
      return reached.boxes !== undefined;
    })
    .toBe(true);
  if (!reached.boxes) throw new Error("no drag geometry");
  return reached.boxes;
};

/** A pointer drag in steps: the browser starts one only once the pointer moves. */
const dragInto = async (page: Page, locators: DragLocators) => {
  const { from, to } = await reachableBoxes(locators);
  await page.mouse.move(from.x + 20, from.y + 20);
  await page.mouse.down();
  await page.mouse.move(from.x + 40, from.y + 40, { steps: 5 });
  await page.mouse.move(to.x + 20, to.y + to.height / 2, { steps: 10 });
  await page.mouse.up();
};

const PICTURE_RANGE = { from: 1, to: 2 } as const;
/** Between "TA" and "IL". */
const TAIL_MIDDLE = 6;

for (const adapter of adapters) {
  test.describe(`${adapter.name} picture markup`, () => {
    test("a dragged picture keeps its markup", async ({ page }) => {
      await open(page, adapter.port);
      await select(page, PICTURE_RANGE.from, PICTURE_RANGE.to);
      // The editing surface takes the browser's own drag events; it sits off
      // screen behind the painted pages, so the drag brings it into view.
      await page.addStyleTag({
        content:
          ".paged-editor__hidden-pm-wrapper { left: 0 !important; top: 0 !important; width: 900px !important; height: 600px !important; opacity: 1 !important; z-index: 2147483647 !important; pointer-events: auto !important; background: white; }",
      });
      const editor = page.locator(".paged-editor__hidden-pm .ProseMirror");
      await dragInto(page, {
        surface: page.locator(".paged-editor__hidden-pm-wrapper"),
        picture: editor.locator("img.docx-image"),
        target: editor.locator("p").filter({ hasText: "TAIL" }),
      });
      await expect
        .poll(async () => {
          const [first, tail] = await savedParagraphs(page);
          return {
            left: first?.includes("<w:drawing"),
            glow: tail?.match(GLOW)?.length,
            oval: tail?.match(OVAL)?.length,
          };
        })
        .toEqual({ left: false, glow: 1, oval: 1 });
    });

    test("a copied picture keeps its markup", async ({ page }) => {
      await open(page, adapter.port);
      await select(page, PICTURE_RANGE.from, PICTURE_RANGE.to);
      await page.keyboard.press("ControlOrMeta+c");
      await select(page, TAIL_MIDDLE, TAIL_MIDDLE);
      await page.keyboard.press("ControlOrMeta+v");
      await expect
        .poll(async () => {
          const xml = (await savedParagraphs(page)).join("");
          return {
            glow: xml.match(GLOW)?.length,
            oval: xml.match(OVAL)?.length,
            ids: new Set(xml.match(/<wp:docPr id="\d+"/gu)).size,
          };
        })
        .toEqual({ glow: 2, oval: 2, ids: 2 });
    });
  });
}
