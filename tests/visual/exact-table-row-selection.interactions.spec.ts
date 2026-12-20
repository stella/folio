import { expect, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import type {} from "../parity/canonicalBridge";
import { reactPort, vuePort } from "../parity/canonicalInteractionAssertions";
import { evaluateCanonicalLoad } from "../parity/canonicalLoadEvaluation";

const adapters = [
  {
    name: "React",
    port: reactPort,
    selection: '[data-testid="selection-overlay"] > *',
    caret: '[data-testid="caret"]',
  },
  {
    name: "Vue",
    port: vuePort,
    selection: ".folio-body-selection-rect",
    caret: ".folio-body-selection-caret",
  },
] as const;

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Lines 20pt tall in a 30pt row: the first shows, the second is cut. */
const LINES = ["E000", "E001", "E002", "E003", "E004"];

const line = (text: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

const EXACT_ROW = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${LINES.map(line).join("")}</w:tc></w:tr></w:tbl>`;

const NESTED = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line("NESTED")}</w:tc></w:tr></w:tbl>${line("OUTER")}</w:tc></w:tr></w:tbl>`;

/** A row of 20pt lines that takes more than one page. */
const SPLIT_LINES = Array.from(
  { length: 50 },
  (_, index) => `S${String(index).padStart(3, "0")}`,
);
const SPLIT_ROW = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${SPLIT_LINES.map(line).join("")}</w:tc></w:tr></w:tbl>`;

/** The row cuts only the space after its line: every letter still shows. */
const CUT_SPACE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="2000" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>WHOLE</w:t></w:r></w:p><w:p/></w:tc></w:tr></w:tbl>`;

/** An empty 20pt line under a full one, in a row that cuts nothing. */
const EMPTY_LINE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${line("ABOVE")}<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr></w:p></w:tc></w:tr></w:tbl>`;

const documentWith = async (table: string): Promise<Buffer> => {
  const zip = new ZipArchive();
  zip.set(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  );
  zip.set(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body>${table}<w:p/><w:p/><w:p/><w:p/><w:p/><w:p/><w:p><w:r><w:t>TAIL</w:t></w:r></w:p></w:body></w:document>`,
  );
  return Buffer.from(await zip.generate());
};

const open = async (
  page: Page,
  { port, table, first }: { port: number; table: string; first: string },
): Promise<void> => {
  await page.goto(`http://localhost:${port}/?session=canonical`);
  await page.waitForFunction(() => globalThis.__folioCanonicalReady === true);
  const bytes = [...(await documentWith(table))];
  expect(await evaluateCanonicalLoad(page, bytes)).toBe(true);
  await expect(page.locator(".layout-page").last()).toContainText("TAIL", {
    timeout: 30_000,
  });
  await page
    .locator(".layout-page")
    .getByText(first, { exact: true })
    .first()
    .click({ position: { x: 4, y: 4 } });
};

/** Zooms the page and lets the adapter's zoom animation end. */
const setZoom = (page: Page, zoom: number): Promise<void> =>
  page.evaluate(async (next) => {
    const ref = globalThis.__folioPlayground?.getEditorRef();
    if (!ref) throw new Error("The editor ref is unavailable.");
    ref.setZoom(next);
    for (let frame = 0; frame < 2; frame++) {
      await new Promise((resolve) => requestAnimationFrame(resolve));
    }
    await Promise.all(
      document
        .getAnimations()
        .filter((animation) => animation instanceof CSSTransition)
        .map((animation) => animation.finished),
    );
  }, zoom);

type Span = { top: number; bottom: number };

const spansOf = (page: Page, selector: string): Promise<Span[]> =>
  page.locator(selector).evaluateAll((elements) =>
    elements.map((element) => {
      const { top, bottom } = element.getBoundingClientRect();
      return { top, bottom };
    }),
  );

/** Brings a page's copy of a line into view; whether a click there reaches it. */
const showsLine = (
  page: Page,
  { pageIndex, text }: { pageIndex: number; text: string },
): Promise<boolean> =>
  page
    .locator(".layout-page")
    .nth(pageIndex)
    .evaluate((sheet, wanted) => {
      const run = [...sheet.querySelectorAll("span")].find(
        (span) => span.textContent === wanted,
      );
      if (!run) return false;
      run.scrollIntoView({ block: "center", behavior: "instant" });
      const { left, top, width, height } = run.getBoundingClientRect();
      const hit = document.elementFromPoint(left + width / 2, top + height / 2);
      // A clip takes no clicks where it hides the line.
      return run.contains(hit);
    }, text);

const expectCaretOn = async (
  page: Page,
  {
    caret,
    pageIndex,
    text,
  }: { caret: string; pageIndex: number; text: string },
): Promise<void> => {
  const run = page
    .locator(".layout-page")
    .nth(pageIndex)
    .getByText(text, { exact: true })
    .first();
  await expect
    .poll(async () => {
      const box = await run.boundingBox();
      const carets = await spansOf(page, caret);
      if (!box) return "no line";
      const middle = box.y + box.height / 2;
      return carets.map(({ top, bottom }) => top < middle && bottom > middle);
    })
    .toEqual([true]);
};

const rowBottom = async (page: Page): Promise<number> => {
  const box = await page.locator(".layout-table-row").first().boundingBox();
  if (!box) throw new TypeError("The exact-height row is not painted.");
  return box.y + box.height;
};

for (const adapter of adapters) {
  test(`selecting through an exact-height row highlights nothing below it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, { port: adapter.port, table: EXACT_ROW, first: "E000" });
    await page.keyboard.press("Home");
    for (const _ of LINES.slice(1)) {
      await page.keyboard.press("Shift+ArrowDown");
    }
    const rects = page.locator(adapter.selection);
    await expect(rects.first()).toBeVisible();
    const boxes = await rects.evaluateAll((elements) =>
      elements.map((element) => {
        const { top, bottom } = element.getBoundingClientRect();
        return { top, bottom };
      }),
    );
    const bottom = await rowBottom(page);
    expect(boxes.filter((box) => box.bottom > bottom + 1)).toEqual([]);
  });

  test(`a caret on a line an exact-height row hides is not drawn below it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, { port: adapter.port, table: EXACT_ROW, first: "E000" });
    for (const _ of LINES.slice(1, 4)) {
      await page.keyboard.press("ArrowDown");
    }
    // Typing proves which line the caret is on.
    await page.keyboard.type("Q");
    await expect
      .poll(() =>
        page.evaluate(
          () => globalThis.__folioCanonical?.snapshot()?.text ?? "",
        ),
      )
      .toMatch(/E\d*Q/u);
    const text = await page.evaluate(
      () => globalThis.__folioCanonical?.snapshot()?.text ?? "",
    );
    const bottom = await rowBottom(page);
    const carets = await page
      .locator(adapter.caret)
      .evaluateAll((elements) =>
        elements.map((element) => element.getBoundingClientRect().bottom),
      );
    expect({
      text,
      below: carets.filter((caret) => caret > bottom + 1),
    }).toEqual({ text, below: [] });
  });

  test(`selecting text in a nested table highlights it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, { port: adapter.port, table: NESTED, first: "NESTED" });
    await page.keyboard.press("Home");
    await page.keyboard.press("Shift+End");
    const rects = page.locator(adapter.selection);
    await expect(rects.first()).toBeVisible();
    const boxes = await rects.evaluateAll((elements) =>
      elements.map((element) => {
        const { top, bottom, width } = element.getBoundingClientRect();
        return { top, bottom, width };
      }),
    );
    const text = await page
      .locator(".layout-page")
      .getByText("NESTED", { exact: true })
      .first()
      .boundingBox();
    if (!text) throw new TypeError("The nested text is not painted.");
    expect(
      boxes.some(
        (box) => box.top < text.y + text.height && box.bottom > text.y,
      ),
    ).toBe(true);
  });

  for (const zoom of [0.5, 1.5]) {
    test(`an exact-height row cuts its highlight and caret at ${zoom * 100}% zoom [${adapter.name}]`, async ({
      page,
    }) => {
      await open(page, { port: adapter.port, table: EXACT_ROW, first: "E000" });
      await setZoom(page, zoom);
      await page.keyboard.press("Home");
      await page.keyboard.press("ArrowDown");
      await page.keyboard.press("ArrowDown");
      await expect(page.locator(adapter.caret)).toHaveCount(0);

      for (const _ of LINES.slice(1, 3)) {
        await page.keyboard.press("Shift+ArrowUp");
      }
      await expect(page.locator(adapter.selection).first()).toBeVisible();
      const bottom = await rowBottom(page);
      const boxes = await spansOf(page, adapter.selection);
      expect(boxes.filter((box) => box.bottom > bottom + 1)).toEqual([]);
    });

    test(`an empty line's caret scales with the page at ${zoom * 100}% zoom [${adapter.name}]`, async ({
      page,
    }) => {
      await open(page, {
        port: adapter.port,
        table: EMPTY_LINE,
        first: "ABOVE",
      });
      const caretHeights = async (): Promise<number[]> =>
        (await spansOf(page, adapter.caret)).map(({ top, bottom }) =>
          Math.round(bottom - top),
        );
      await page.keyboard.press("ArrowDown");
      await expect(page.locator(adapter.caret)).toHaveCount(1);
      const [unzoomed = 0] = await caretHeights();
      expect(unzoomed).toBeGreaterThan(0);

      await setZoom(page, zoom);
      await page.keyboard.press("ArrowUp");
      await page.keyboard.press("ArrowDown");
      await expect.poll(caretHeights).toEqual([Math.round(unzoomed * zoom)]);
    });
  }

  test(`the caret shows on each page of a split row [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, { port: adapter.port, table: SPLIT_ROW, first: "S000" });
    let lastOnFirst = 0;
    for (const [index, text] of SPLIT_LINES.entries()) {
      if (!(await showsLine(page, { pageIndex: 0, text }))) break;
      lastOnFirst = index;
    }
    expect(lastOnFirst).toBeGreaterThan(5);
    expect(lastOnFirst).toBeLessThan(SPLIT_LINES.length - 5);

    const last = SPLIT_LINES[lastOnFirst] ?? "";
    const next = SPLIT_LINES[lastOnFirst + 1] ?? "";
    await showsLine(page, { pageIndex: 0, text: last });
    await page
      .locator(".layout-page")
      .nth(0)
      .getByText(last, { exact: true })
      .click();
    await expectCaretOn(page, {
      caret: adapter.caret,
      pageIndex: 0,
      text: last,
    });

    await page.keyboard.press("ArrowDown");
    await expectCaretOn(page, {
      caret: adapter.caret,
      pageIndex: 1,
      text: next,
    });
  });

  test(`a row that cuts only space leaves the caret and highlight whole [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, { port: adapter.port, table: CUT_SPACE, first: "WHOLE" });
    await expectCaretOn(page, {
      caret: adapter.caret,
      pageIndex: 0,
      text: "WHOLE",
    });
    await page.keyboard.press("Home");
    await page.keyboard.press("Shift+End");
    const run = await page
      .locator(".layout-page")
      .getByText("WHOLE", { exact: true })
      .first()
      .boundingBox();
    if (!run) throw new TypeError("The line is not painted.");
    await expect
      .poll(async () =>
        (await spansOf(page, adapter.selection)).map(({ top, bottom }) => [
          Math.round(top - run.y),
          Math.round(bottom - run.y - run.height),
        ]),
      )
      .toEqual([[0, 0]]);
  });
}
