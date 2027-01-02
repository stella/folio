import { test } from "@playwright/test";
import type { Page } from "@playwright/test";
/**
 * The toolbar over the document (`toolbarPlacement: "overlay"`), in both
 * adapters: what the reader works on is never beneath it, and the page around
 * it still takes the pointer.
 */
import { writeFile } from "node:fs/promises";

import { ZipArchive } from "@stll/docx-core/zip";

import { generateDocxFixture } from "../support/validatedDocxFixture";
import {
  ensureLiveView,
  expect,
  forEachAdapter,
  isWebKit,
  openEditor,
} from "./parity-fixture";
import type { AdapterFixture } from "./parity-fixture";
import type { PlaygroundHostProps } from "./playgroundHostProps";

// Headless Chromium hides scrollbars unless told otherwise.
test.use({ launchOptions: { ignoreDefaultArgs: ["--hide-scrollbars"] } });

const LONG_DOCUMENT = "performance-1500-paragraphs.docx";
const CARET = "[data-folio-caret-rect]";
const FRAME = ".folio-toolbar-overlay";

const openOverlay = async (page: Page, adapter: AdapterFixture) => {
  await page.setViewportSize({ width: 1280, height: 700 });
  await page.emulateMedia({ reducedMotion: "reduce" });
  await openEditor(page, adapter, `${LONG_DOCUMENT}&toolbar=overlay`);
  await ensureLiveView(page);
  await expect(page.locator(FRAME)).toBeVisible();
};

const scrollTo = async (page: Page, top: number) =>
  await page
    .locator("[data-folio-scroll]")
    .evaluate(
      (root, to) => root.scrollTo({ top: to, behavior: "instant" }),
      top,
    );

/** The part of the root the document shows in, in client pixels. */
const visibleBand = async (page: Page) =>
  await page.evaluate(() => {
    const root = document.querySelector("[data-folio-scroll]");
    if (!root) throw new TypeError("The scroll root is missing");
    const { top, bottom } = root.getBoundingClientRect();
    const inset = Number.parseFloat(getComputedStyle(root).scrollPaddingTop);
    return { top: top + (Number.isNaN(inset) ? 0 : inset), bottom };
  });

type Placement = Parameters<PlaygroundHostProps["setToolbarPlacement"]>[0];

const setPlacement = async (page: Page, placement: Placement) =>
  await page.evaluate((next) => {
    globalThis.__folioHostProps?.setToolbarPlacement(next);
  }, placement);

/** Where the pages in view stand, from the top of the visible part. */
const pageTops = async (page: Page) => {
  const { top: edge } = await visibleBand(page);
  return await page.locator(".layout-page").evaluateAll(
    (pages, from) =>
      pages
        .map((element) => element.getBoundingClientRect())
        .filter(({ top, bottom }) => bottom > from && top < innerHeight)
        .map(({ top }) => Math.round(top - from)),
    edge,
  );
};

/** Resizing and zooming lay the pages out again and then restore the place. */
const waitForStillPages = async (page: Page) => {
  let last = "";
  await expect(async () => {
    const now = JSON.stringify([await scrollTop(page), await pageTops(page)]);
    const still = now === last;
    last = now;
    expect(still).toBe(true);
  }).toPass({ intervals: [200], timeout: 8_000 });
};

const scrollTop = async (page: Page) =>
  await page.locator("[data-folio-scroll]").evaluate((root) => root.scrollTop);

/** Clear of the toolbar above and of the root's edge below. */
const expectUncovered = async (page: Page, selector: string) => {
  await expect(async () => {
    const seen = await page.evaluate(
      ([target, frame]) => {
        const box = document
          .querySelector(target ?? "")
          ?.getBoundingClientRect();
        const toolbar = document
          .querySelector(frame ?? "")
          ?.getBoundingClientRect();
        const root = document
          .querySelector("[data-folio-scroll]")
          ?.getBoundingClientRect();
        if (!box || !toolbar || !root) return null;
        return {
          belowToolbar: box.top - toolbar.bottom,
          aboveEdge: root.bottom - box.bottom,
        };
      },
      [selector, FRAME],
    );
    expect(seen?.belowToolbar).toBeGreaterThanOrEqual(0);
    expect(seen?.aboveEdge).toBeGreaterThanOrEqual(0);
  }).toPass({ timeout: 5_000 });
};

/** Put the caret in a line in the middle of the view. */
const clickIntoText = async (page: Page) => {
  const { top, bottom } = await visibleBand(page);
  const middle = (top + bottom) / 2;
  const line = await page
    .locator(".layout-page .layout-run-text")
    .evaluateAll((runs, y) => {
      const boxes = runs
        .map((run) => run.getBoundingClientRect())
        .filter(({ left, width }) => left + 6 < innerWidth && width > 12)
        .map(({ left, top: start, height }) => ({
          x: Math.max(left, 30) + 6,
          y: start + height / 2,
        }));
      return boxes.toSorted((a, b) => Math.abs(a.y - y) - Math.abs(b.y - y))[0];
    }, middle);
  if (!line) throw new TypeError("No text is painted in view");
  await page.mouse.click(line.x, line.y);
  await expectUncovered(page, CARET);
};

forEachAdapter(
  "a floating toolbar never covers the caret the arrow keys move up",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    const before = await scrollTop(page);
    for (let step = 0; step < 30; step++) await page.keyboard.press("ArrowUp");
    expect(await scrollTop(page)).toBeLessThan(before);
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "search centres its match clear of the toolbar, as in a row",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await clickIntoText(page);
    await page.keyboard.press("ControlOrMeta+f");
    const query = page
      .getByTestId("find-replace-dialog")
      .locator("input")
      .first();
    await query.fill("paragraph 4");
    const expectCentredInVisibleBand = async () => {
      await expectUncovered(
        page,
        '[data-find-match-index][data-current="true"]',
      );
      // The mark moves a frame before the page follows it.
      await expect(async () => {
        const band = await visibleBand(page);
        const matchCenter = await page
          .locator('[data-find-match-index][data-current="true"]')
          .evaluate((el) => {
            const r = el.getBoundingClientRect();
            return (r.top + r.bottom) / 2;
          });
        const visibleCenter = (band.top + band.bottom) / 2;
        expect(Math.abs(matchCenter - visibleCenter)).toBeLessThanOrEqual(20);
      }).toPass({ timeout: 5_000 });
    };
    for (let step = 0; step < 12; step++) await query.press("Enter");
    await expectCentredInVisibleBand();
    for (let step = 0; step < 6; step++) await query.press("Shift+Enter");
    await expectCentredInVisibleBand();
  },
);

forEachAdapter(
  "the spacing around the floating toolbar belongs to the page",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const hits = await page.evaluate((selector) => {
      const frame = document.querySelector(selector);
      const root = document.querySelector("[data-folio-scroll]");
      if (!frame || !root) return null;
      const { left, right, top, bottom } = frame.getBoundingClientRect();
      const inRoot = (x: number, y: number) =>
        root.contains(document.elementFromPoint(x, y));
      const center = (left + right) / 2;
      return {
        above: inRoot(center, top + 3),
        below: inRoot(center, bottom - 3),
        bar: inRoot(center, (top + bottom) / 2),
      };
    }, FRAME);
    expect(hits).toEqual({ above: true, below: true, bar: false });
    const before = await scrollTop(page);
    const frame = await page.locator(FRAME).boundingBox();
    if (!frame) throw new TypeError("The toolbar is missing");
    await page.mouse.move(frame.x + frame.width / 2, frame.y + 3);
    await page.mouse.wheel(0, 300);
    await expect.poll(() => scrollTop(page)).toBeGreaterThan(before);
  },
);

forEachAdapter(
  "the document keeps its place when the toolbar starts or stops floating",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const before = await pageTops(page);
    expect(before).not.toHaveLength(0);
    for (const placement of ["row", "overlay"] as const) {
      await setPlacement(page, placement);
      await expect(page.locator(FRAME)).toHaveCount(
        placement === "overlay" ? 1 : 0,
      );
      expect(await scrollTop(page)).toBe(3000);
      await expect.poll(() => pageTops(page)).toEqual(before);
    }
  },
);

forEachAdapter(
  "the document keeps its place when it becomes read-only and editable again",
  async (adapter, { page }) => {
    test.fail(
      adapter.name === "vue" && isWebKit(page),
      "read-only takes the ruler out of the flow, and WebKit has no scroll anchoring to keep the pages in place",
    );
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const before = await pageTops(page);
    for (const nextReadOnly of [true, false] as const) {
      await page.evaluate((value) => {
        globalThis.__folioHostProps?.setReadOnly(value);
      }, nextReadOnly);
      await waitForStillPages(page);
      if (adapter.name === "react" && nextReadOnly) {
        // React unmounts the toolbar in readOnly; overlay measures clean up.
        await expect(page.locator(FRAME)).toHaveCount(0);
        const rootTop = await page
          .locator("[data-folio-scroll]")
          .evaluate((r) => r.getBoundingClientRect().top);
        expect((await visibleBand(page)).top).toBe(rootTop);
      } else {
        await expect(page.locator(FRAME)).toBeVisible();
        if (adapter.name === "vue")
          expect(await pageTops(page)).toEqual(before);
        expect((await visibleBand(page)).top).toBe(
          await page
            .locator(FRAME)
            .evaluate((frame) => frame.getBoundingClientRect().bottom),
        );
      }
    }
  },
);

forEachAdapter(
  "a toolbar that grows while the page is scrolled still clears the caret",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    const before = await visibleBand(page);
    await page.addStyleTag({
      content: `${FRAME} > :last-child { min-height: 140px; }`,
    });
    await expect
      .poll(async () => (await visibleBand(page)).top)
      .toBeGreaterThan(before.top + 40);
    expect((await visibleBand(page)).top).toBe(
      await page
        .locator(FRAME)
        .evaluate((frame) => frame.getBoundingClientRect().bottom),
    );
    for (let step = 0; step < 20; step++) await page.keyboard.press("ArrowUp");
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "a narrow window and a large zoom keep the caret clear",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await page.setViewportSize({ width: 480, height: 700 });
    await page.evaluate(() => {
      window.__folioPlayground?.getEditorRef()?.setZoom(1.5);
    });
    await waitForStillPages(page);
    await scrollTo(page, 3000);
    await waitForStillPages(page);
    await clickIntoText(page);
    for (let step = 0; step < 15; step++) await page.keyboard.press("ArrowUp");
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "Page Down and Page Up skip no line behind the toolbar",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    const { top, bottom } = await visibleBand(page);
    const maxStep = bottom - top;
    const beforeDown = await scrollTop(page);
    await page.keyboard.press("PageDown");
    await expect.poll(() => scrollTop(page)).toBeGreaterThan(beforeDown);
    const afterDown = await scrollTop(page);
    expect(afterDown - beforeDown).toBeLessThanOrEqual(maxStep);
    await expectUncovered(page, CARET);
    await page.keyboard.press("PageUp");
    await expect.poll(() => scrollTop(page)).toBeLessThan(afterDown);
    const afterUp = await scrollTop(page);
    expect(afterDown - afterUp).toBeLessThanOrEqual(maxStep);
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "typing at a visible caret keeps it clear of the toolbar",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    await tuckCaretUnderToolbar(page);
    await page.keyboard.type("typed words");
    await expect
      .poll(() => page.evaluate(() => window.__folioParity?.getDocumentText()))
      .toContain("typed words");
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "a selection dragged to the toolbar's edge scrolls up",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const { top, bottom } = await visibleBand(page);
    await page.mouse.move(640, (top + bottom) / 2);
    await page.mouse.down();
    // Within the edge zone below the toolbar, far from the root's own edge.
    await page.mouse.move(600, top + 20, { steps: 6 });
    await expect.poll(() => scrollTop(page)).toBeLessThan(2900);
    await page.mouse.up();
    expect(
      await page.evaluate(() => window.__folioParity?.getSelectedText()),
    ).not.toBe("");
  },
);

forEachAdapter(
  "a tool's menu opens above the page and takes the pointer",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    await page
      .locator(FRAME)
      .locator('[aria-haspopup="listbox"]')
      .filter({ visible: true })
      .first()
      .click();
    // Vue draws its own list of buttons.
    const options = page
      .getByRole("option")
      .or(page.locator(".toolbar-dropdown__item"))
      .filter({ visible: true });
    await expect(options.first()).toBeVisible();
    const box = await options.first().boundingBox();
    if (!box) throw new TypeError("The menu is not painted");
    expect(
      await page.evaluate(
        ([x, y]) =>
          document
            .elementFromPoint(x ?? 0, y ?? 0)
            ?.closest('[role="option"], .toolbar-dropdown__item') !== null,
        [box.x + box.width / 2, box.y + box.height / 2],
      ),
    ).toBe(true);
  },
);

for (const direction of ["ltr", "rtl"] as const) {
  forEachAdapter(
    `the floating toolbar leaves the scrollbar free (${direction})`,
    async (adapter, { page }) => {
      await openOverlay(page, adapter);
      await page.addStyleTag({
        content:
          "[data-folio-scroll]::-webkit-scrollbar { width: 14px; } [data-folio-scroll] { overflow-y: scroll !important; scrollbar-width: auto !important; scrollbar-color: auto !important; }",
      });
      await page.evaluate((dir) => {
        for (const shell of document.querySelectorAll(
          ".pg-shell, .pg-vue-shell",
        ))
          shell.setAttribute("dir", dir);
      }, direction);
      await expect(async () => {
        const seen = await page.evaluate((selector) => {
          const root = document.querySelector<HTMLElement>(
            "[data-folio-scroll]",
          );
          const frame = document.querySelector(selector);
          if (!root || !frame) return null;
          const outer = root.getBoundingClientRect();
          const box = frame.getBoundingClientRect();
          return {
            scrollbar: root.offsetWidth - root.clientWidth,
            start: box.left - (outer.left + root.clientLeft),
            end: outer.left + root.clientLeft + root.clientWidth - box.right,
          };
        }, FRAME);
        expect(seen).toEqual({ scrollbar: 14, start: 0, end: 0 });
      }).toPass({ timeout: 5_000 });
    },
  );
}

forEachAdapter(
  "the sticky horizontal ruler stays below a floating toolbar",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 640);
    const ruler = page.locator(".docx-horizontal-ruler").first();
    await expect(ruler).toBeVisible();
    const { rulerTop, barBottom } = await page.evaluate((frame) => {
      const rulerBox = document
        .querySelector(".docx-horizontal-ruler")
        ?.getBoundingClientRect();
      const barBox = document.querySelector(frame)?.getBoundingClientRect();
      if (!rulerBox || !barBox) return { rulerTop: -1, barBottom: 0 };
      return { rulerTop: rulerBox.top, barBottom: barBox.bottom };
    }, FRAME);
    expect(rulerTop).toBeGreaterThanOrEqual(barBottom - 1);
  },
);

/** The software renderer lets a masked blur run out towards the root's sides. */
const BLUR_EDGE = 48;

/**
 * Where the page passes under the bar's lower edge and the ruler: the gap
 * between the two over the whole root, and the strips at the ruler's ends.
 */
const stripsAroundRuler = async (page: Page) =>
  await page.evaluate(
    ([frame, edge]) => {
      const bar = document
        .querySelector(`${frame} > :last-child`)
        ?.getBoundingClientRect();
      const band = document
        .querySelector('[data-testid="folio-horizontal-ruler"]')
        ?.getBoundingClientRect();
      const ruler = document
        .querySelector(".docx-horizontal-ruler")
        ?.getBoundingClientRect();
      const root = document.querySelector("[data-folio-scroll]");
      if (!bar || !band || !ruler || !root)
        throw new TypeError("The ruler is missing");
      const { left } = root.getBoundingClientRect();
      const start = Math.ceil(left + edge);
      const end = Math.floor(left + root.clientWidth - edge);
      const beside = { y: band.top, height: band.height };
      // The ruler's own shadow is strongest at its edge.
      const shadow = 2;
      return {
        gap: {
          x: start,
          y: bar.bottom,
          width: end - start,
          height: band.top - bar.bottom,
        },
        ends: [
          {
            ...beside,
            x: start,
            width: Math.floor(ruler.left) - shadow - start,
          },
          {
            ...beside,
            x: Math.ceil(ruler.right) + shadow,
            width: end - Math.ceil(ruler.right) - shadow,
          },
        ].filter(({ width }) => width > 0),
      };
    },
    [FRAME, BLUR_EDGE] as const,
  );

type Clip = { x: number; y: number; width: number; height: number };

/**
 * A part of the window as it is painted: its pixels, and the largest step in
 * lightness between two neighbours on a line. Cut out of a whole picture: a
 * picture of a clip blurs only what lies in the clip.
 */
const readPaint = async (page: Page, clip: Clip, picture: Buffer) => {
  return await page.evaluate(
    async ({ data, x, y, width, height }) => {
      const image = new Image();
      image.src = `data:image/png;base64,${data}`;
      await image.decode();
      const context = new OffscreenCanvas(width, height).getContext("2d");
      if (!context) throw new TypeError("No canvas to read the picture with");
      const scale = image.width / innerWidth;
      context.drawImage(
        image,
        x * scale,
        y * scale,
        width * scale,
        height * scale,
        0,
        0,
        width,
        height,
      );
      const { data: pixels } = context.getImageData(0, 0, width, height);
      const lightness = (at: number) =>
        0.299 * (pixels[at] ?? 0) +
        0.587 * (pixels[at + 1] ?? 0) +
        0.114 * (pixels[at + 2] ?? 0);
      let sharpestStep = 0;
      for (let at = 4; at < pixels.length; at += 4) {
        if ((at / 4) % width === 0) continue;
        sharpestStep = Math.max(
          sharpestStep,
          Math.abs(lightness(at) - lightness(at - 4)),
        );
      }
      return { pixels: pixels.join(), sharpestStep };
    },
    { data: picture.toString("base64"), ...clip },
  );
};

/** Letters on paper step by far more; a blurred line by less. */
const SOFT_STEP = 12;

const PICTURES_WITHOUT_BLUR =
  "this browser's pictures leave every backdrop blur out, so they cannot judge the toolbar's";

const BACKDROP_BLURS = {
  plain: "-webkit-backdrop-filter: blur(16px); backdrop-filter: blur(16px)",
  fromProperty:
    "--size: 16px; -webkit-backdrop-filter: blur(var(--size)); backdrop-filter: blur(var(--size))",
  masked:
    "-webkit-backdrop-filter: blur(16px); backdrop-filter: blur(16px); -webkit-mask-image: linear-gradient(black, black); mask-image: linear-gradient(black, black)",
} as const;

/** Which ways to blur a striped backdrop a picture of the window shows. */
const readBlurs = async (page: Page) => {
  await page.setContent(
    `<body style="margin:0;height:600px;background:repeating-linear-gradient(90deg, black 0 4px, white 4px 8px)">${Object.values(
      BACKDROP_BLURS,
    )
      .map(
        (style, at) =>
          `<div style="position:absolute;left:0;top:${at * 200}px;width:800px;height:160px;${style}"></div>`,
      )
      .join("")}</body>`,
  );
  const picture = await page.screenshot();
  const isSoft = async (at: number) =>
    (
      await readPaint(
        page,
        { x: 200, y: at * 200 + 60, width: 400, height: 40 },
        picture,
      )
    ).sharpestStep < SOFT_STEP;
  return {
    plain: await isSoft(0),
    fromProperty: await isSoft(1),
    masked: await isSoft(2),
  } satisfies Record<keyof typeof BACKDROP_BLURS, boolean>;
};

/**
 * The cases below judge the blur by a picture. This one tells whether pictures
 * show a blur at all, and whether one that takes its size from a custom
 * property or stands under a mask, as the toolbar's does, is painted too.
 */
test("a picture of the window shows a blurred backdrop", async ({ page }) => {
  const blurs = await readBlurs(page);
  test.skip(isWebKit(page) && !blurs.plain, PICTURES_WITHOUT_BLUR);
  expect(blurs).toEqual({ plain: true, fromProperty: true, masked: true });
});

const GAP_VIEWS = [
  { name: "a wide window", width: 1280, dark: false, sideways: 0 },
  { name: "a dark theme", width: 1280, dark: true, sideways: 0 },
  { name: "a phone", width: 390, dark: false, sideways: 0 },
  { name: "a page scrolled sideways", width: 390, dark: false, sideways: 260 },
] as const;

for (const { name, width, dark, sideways } of GAP_VIEWS) {
  forEachAdapter(
    `the page is only soft shapes between the floating toolbar and the ruler: ${name}`,
    async (adapter, { page }) => {
      test.skip(
        isWebKit(page) && !(await readBlurs(page)).plain,
        PICTURES_WITHOUT_BLUR,
      );
      await openOverlay(page, adapter);
      await page.setViewportSize({ width, height: 700 });
      await page.evaluate((on) => {
        document.documentElement.classList.toggle("dark", on);
      }, dark);
      // The bar's shadow reaches the gap too. Hidden, the frame keeps its size.
      await page.addStyleTag({
        content: `${FRAME}, ${FRAME} * { visibility: hidden !important; }`,
      });
      await scrollTo(page, 3000);
      await page
        .locator("[data-folio-scroll]")
        .evaluate((root, left) => root.scrollTo({ left }), sideways);
      await waitForStillPages(page);
      const { gap: clip, ends } = await stripsAroundRuler(page);
      expect(clip.height).toBeGreaterThan(0);

      const paints = new Set<string>();
      let linesUnderGap = 0;
      // The first page has the vertical ruler beside it.
      for (const top of [300, 307, 314, 321, 3000, 3007, 3014, 3021]) {
        await scrollTo(page, top);
        await waitForStillPages(page);
        linesUnderGap += await page
          .locator(".layout-page .layout-run-text")
          .evaluateAll(
            (runs, gap) =>
              runs
                .map((run) => run.getBoundingClientRect())
                .filter(
                  ({ top, bottom, left, right }) =>
                    top < gap.y + gap.height &&
                    bottom > gap.y &&
                    left < gap.x + gap.width &&
                    right > gap.x,
                ).length,
            clip,
          );
        const picture = await page.screenshot();
        const paint = await readPaint(page, clip, picture);
        paints.add(paint.pixels);
        if (paint.sharpestStep >= SOFT_STEP)
          await writeFile(
            test.info().outputPath(`gap-at-${String(top)}.png`),
            picture,
          );
        expect(paint.sharpestStep).toBeLessThan(SOFT_STEP);
        for (const end of ends)
          expect(
            (await readPaint(page, end, picture)).sharpestStep,
          ).toBeLessThan(SOFT_STEP);
      }
      expect(linesUnderGap).toBeGreaterThan(0);
      expect(paints.size).toBeGreaterThan(1);
    },
  );
}

const buildBlankPageTwoDocx = (): Promise<Uint8Array> => {
  const zip = new ZipArchive();
  const options = { modified: new Date("2026-01-01T00:00:00.000Z") };
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
    options,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    options,
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:pPr><w:r><w:t>Page one</w:t></w:r></w:p><w:p><w:r><w:t>Page three</w:t></w:r></w:p><w:sectPr><w:type w:val="oddPage"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    options,
  );
  return generateDocxFixture(zip, "toolbar-overlay:blank-page-two");
};

forEachAdapter(
  "jumping to a blank page lands its top below the floating toolbar",
  async (adapter, { page }) => {
    const bytes = await buildBlankPageTwoDocx();
    await page.setViewportSize({ width: 1280, height: 700 });
    await page.emulateMedia({ reducedMotion: "reduce" });
    await page.route("**/fixtures/blank-page-two.docx", (route) =>
      route.fulfill({
        contentType:
          "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        body: Buffer.from(bytes),
      }),
    );
    await openEditor(page, adapter, "blank-page-two.docx&toolbar=overlay");
    await ensureLiveView(page);
    await expect(page.locator(FRAME)).toBeVisible();
    await expect
      .poll(() =>
        page.evaluate(() => window.__folioParity?.getTotalPages() ?? 0),
      )
      .toBe(3);
    await page.evaluate(() => {
      window.__folioPlayground?.getEditorRef()?.scrollToPage(2);
    });
    await expect(async () => {
      const seen = await page.evaluate((frame) => {
        const pageEl = document.querySelector('[data-page-number="2"]');
        const bar = document.querySelector(frame);
        if (!pageEl || !bar) return null;
        return (
          pageEl.getBoundingClientRect().top -
          bar.getBoundingClientRect().bottom
        );
      }, FRAME);
      expect(seen).not.toBeNull();
      expect(seen).toBeGreaterThanOrEqual(-1);
    }).toPass({ timeout: 5_000 });
  },
);

/** A key scrolls its line into view first and paints the caret a frame later. */
const waitForStillCaret = async (page: Page) => {
  let last = "";
  await expect(async () => {
    const box = await page.locator(CARET).boundingBox();
    const now = JSON.stringify([await scrollTop(page), box]);
    const still = box !== null && now === last;
    last = now;
    expect(still).toBe(true);
  }).toPass({ intervals: [100], timeout: 5_000 });
};

/** Scroll so the painted caret sits behind the floating toolbar. */
const tuckCaretUnderToolbar = async (page: Page) => {
  await waitForStillCaret(page);
  await page.evaluate(
    ([caretSelector, frameSelector]) => {
      const root = document.querySelector("[data-folio-scroll]");
      const caret = document
        .querySelector(caretSelector ?? "")
        ?.getBoundingClientRect();
      const bar = document
        .querySelector(frameSelector ?? "")
        ?.getBoundingClientRect();
      if (!root || !caret || !bar) {
        throw new TypeError("Missing root, caret, or floating toolbar");
      }
      const targetY = bar.top + Math.min(16, bar.height / 3);
      root.scrollTo({
        top: root.scrollTop + (caret.top - targetY),
        behavior: "instant",
      });
    },
    [CARET, FRAME],
  );
  const underBar = await page.evaluate(
    ([caretSelector, frameSelector]) => {
      const caret = document
        .querySelector(caretSelector ?? "")
        ?.getBoundingClientRect();
      const bar = document
        .querySelector(frameSelector ?? "")
        ?.getBoundingClientRect();
      return Boolean(
        caret && bar && caret.bottom > bar.top && caret.top < bar.bottom,
      );
    },
    [CARET, FRAME],
  );
  expect(underBar).toBe(true);
};

forEachAdapter(
  "ArrowLeft and ArrowRight reveal a caret that sits behind the floating toolbar",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    await tuckCaretUnderToolbar(page);
    await page.keyboard.press("ArrowRight");
    await expectUncovered(page, CARET);
    await tuckCaretUnderToolbar(page);
    await page.keyboard.press("ArrowLeft");
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "Home and End reveal a caret that sits behind the floating toolbar",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    await clickIntoText(page);
    await tuckCaretUnderToolbar(page);
    await page.keyboard.press("End");
    await expectUncovered(page, CARET);
    await tuckCaretUnderToolbar(page);
    await page.keyboard.press("Home");
    await expectUncovered(page, CARET);
  },
);

forEachAdapter(
  "prefers-contrast: more makes the floating toolbar solid and print clears its shadow",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await page.emulateMedia({ contrast: "more", forcedColors: "none" });
    const moreContrast = await page.evaluate((frame) => {
      const el = document.querySelector(frame);
      if (!el) return null;
      const style = getComputedStyle(el);
      return {
        blur: style.getPropertyValue("--folio-toolbar-blur").trim(),
        tint: style.getPropertyValue("--folio-toolbar-tint").trim(),
      };
    }, FRAME);
    expect(moreContrast).toEqual({ blur: "0px", tint: "100%" });
    await page.emulateMedia({ contrast: "no-preference", media: "print" });
    const printShadow = await page.evaluate((frame) => {
      const el = document.querySelector(frame);
      return el ? getComputedStyle(el, "::after").boxShadow : null;
    }, FRAME);
    expect(printShadow).toBe("none");
  },
);

forEachAdapter(
  "floating toolbar reads host --soft-surface-* live and falls back to generated defaults",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    const readTokens = () =>
      page.evaluate((frame) => {
        const el = document.querySelector(frame);
        if (!el) return null;
        const style = getComputedStyle(el);
        return {
          blur: style.getPropertyValue("--folio-toolbar-blur").trim(),
          tint: style.getPropertyValue("--folio-toolbar-tint").trim(),
        };
      }, FRAME);
    expect(await readTokens()).toEqual({ blur: "16px", tint: "70%" });
    await page.addStyleTag({
      content: ":root { --soft-surface-blur: 24px; --soft-surface-tint: 85%; }",
    });
    expect(await readTokens()).toEqual({ blur: "24px", tint: "85%" });
    await page.emulateMedia({ contrast: "more", forcedColors: "none" });
    expect(await readTokens()).toEqual({ blur: "0px", tint: "100%" });
  },
);

forEachAdapter(
  "the floating toolbar veil reaches from the top gutter to below the ruler, takes no clicks and is solid in forced colors",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await scrollTo(page, 3000);
    const host = page.locator(".folio-toolbar-overlay-host");
    await expect(host).toHaveCount(1);
    const state = await page.evaluate((frame) => {
      const bar = document.querySelector(frame);
      const veilHost = bar?.closest(".folio-toolbar-overlay-host");
      const ruler = document.querySelector(
        '[data-testid="folio-horizontal-ruler"]',
      );
      const root = document.querySelector("[data-folio-scroll]");
      if (!bar || !veilHost || !ruler || !root) return null;
      const barRect = bar.getBoundingClientRect();
      const rulerRect = ruler.getBoundingClientRect();
      const blur = getComputedStyle(veilHost, "::before");
      const tint = getComputedStyle(veilHost, "::after");
      const top =
        veilHost.getBoundingClientRect().top + Number.parseFloat(blur.top);
      const middle = (barRect.left + barRect.right) / 2;
      const passesThrough = (y: number) =>
        root.contains(document.elementFromPoint(middle, y));
      return {
        startsWithFrame: Math.abs(top - barRect.top) <= 1,
        // It lets the page out only past the ruler.
        endsBelowRuler:
          top + Number.parseFloat(blur.height) - rulerRect.bottom > 0,
        sameReach: blur.height === tint.height,
        pointerEvents: [blur.pointerEvents, tint.pointerEvents],
        topGutterPassesThrough: passesThrough(barRect.top + 3),
        gapPassesThrough: passesThrough(rulerRect.top - 3),
      };
    }, FRAME);
    expect(state).toEqual({
      startsWithFrame: true,
      endsBelowRuler: true,
      sameReach: true,
      pointerEvents: ["none", "none"],
      topGutterPassesThrough: true,
      gapPassesThrough: true,
    });
    await page.emulateMedia({ forcedColors: "active" });
    const { gap } = await stripsAroundRuler(page);
    const paints = new Set<string>();
    for (const top of [3000, 3007, 3014, 3021]) {
      await scrollTo(page, top);
      await waitForStillPages(page);
      const paint = await readPaint(page, gap, await page.screenshot());
      paints.add(paint.pixels);
      // Colours are rounded to one level of lightness.
      expect(Math.round(paint.sharpestStep)).toBeLessThanOrEqual(1);
    }
    expect(paints.size).toBe(1);
    await page.emulateMedia({ forcedColors: "none" });
    await setPlacement(page, "row");
    await expect(host).toHaveCount(0);
  },
);

/** The ruler against the page in view, and whether its markers take a click. */
const readRulerPlace = async (page: Page) =>
  await page.evaluate(() => {
    const ruler = document.querySelector(".docx-horizontal-ruler");
    const sheet = document
      .querySelector(".layout-page")
      ?.getBoundingClientRect();
    const root = document.querySelector("[data-folio-scroll]");
    if (!ruler || !sheet || !root) throw new TypeError("The ruler is missing");
    const box = ruler.getBoundingClientRect();
    const shown = Math.max(box.left, 0) + 20;
    return {
      scrolled: root.scrollLeft,
      pageLeft: sheet.left,
      offset: box.left - sheet.left,
      extraWidth: box.width - sheet.width,
      reachable: [shown, shown + 120, shown + 240].every((x) =>
        ruler.contains(document.elementFromPoint(x, box.top + box.height / 2)),
      ),
    };
  });

forEachAdapter(
  "the ruler below a floating toolbar is as wide as the page and moves with it sideways",
  async (adapter, { page }) => {
    await openOverlay(page, adapter);
    await waitForStillPages(page);
    const wide = await readRulerPlace(page);
    expect(Math.abs(wide.offset)).toBeLessThan(1);
    expect(Math.abs(wide.extraWidth)).toBeLessThan(1);
    expect(wide.reachable).toBe(true);

    await page.setViewportSize({ width: 390, height: 700 });
    await waitForStillPages(page);
    const before = await readRulerPlace(page);
    expect(Math.abs(before.extraWidth)).toBeLessThan(1);
    await page
      .locator("[data-folio-scroll]")
      .evaluate((root) => root.scrollTo({ left: 200 }));
    await expect(async () => {
      const after = await readRulerPlace(page);
      expect(after.scrolled).toBe(200);
      expect(before.pageLeft - after.pageLeft).toBeCloseTo(200, 0);
      expect(after.offset).toBeCloseTo(before.offset, 0);
      expect(after.reachable).toBe(true);
    }).toPass({ timeout: 5_000 });
  },
);
