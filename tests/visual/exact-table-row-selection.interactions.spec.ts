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

type Adapter = (typeof adapters)[number];

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/** Lines 20pt tall in a 30pt row: the first shows, the second is cut. */
const LINES = ["E000", "E001", "E002", "E003", "E004"];

const lineXml = (text: string): string =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;

const EXACT_ROW = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${LINES.map(lineXml).join("")}</w:tc></w:tr></w:tbl>`;

const NESTED = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/></w:tcPr><w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${lineXml("NESTED")}</w:tc></w:tr></w:tbl>${lineXml("OUTER")}</w:tc></w:tr></w:tbl>`;

/** A row of 20pt lines that takes more than one page. */
const SPLIT_LINES = Array.from(
  { length: 50 },
  (_, index) => `S${String(index).padStart(3, "0")}`,
);
const SPLIT_ROW = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${SPLIT_LINES.map(lineXml).join("")}</w:tc></w:tr></w:tbl>`;

/** The row cuts only the space after its line: every letter still shows. */
const CUT_SPACE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="2000" w:line="400" w:lineRule="exact"/></w:pPr><w:r><w:t>WHOLE</w:t></w:r></w:p><w:p/></w:tc></w:tr></w:tbl>`;

/** An empty 20pt line under a full one, in a row that cuts nothing. */
const EMPTY_LINE = `<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${lineXml("ABOVE")}<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr></w:p></w:tc></w:tr></w:tbl>`;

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
  adapter: Adapter,
  { table, first }: { table: string; first: string },
): Promise<void> => {
  await page.goto(`http://localhost:${adapter.port}/?session=canonical`);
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
  await caretOn(page, adapter, { text: first });
};

/** Zooms a page shown at 100% and waits until it is painted at that zoom. */
const setZoom = async (page: Page, zoom: number): Promise<void> => {
  const paintedWidth = (): Promise<number> =>
    page
      .locator(".layout-page")
      .first()
      .evaluate((sheet) => sheet.getBoundingClientRect().width);
  const unzoomed = await paintedWidth();
  await page.evaluate((next) => {
    const ref = globalThis.__folioPlayground?.getEditorRef();
    if (!ref) throw new Error("The editor ref is unavailable.");
    ref.setZoom(next);
  }, zoom);
  await expect.poll(paintedWidth).toBeCloseTo(unzoomed * zoom, 1);
};

type Box = { left: number; top: number; right: number; bottom: number };

type Line = { text: string; pageIndex?: number };

type Drawn = {
  line: Box;
  /** The bottom of the first table row. */
  rowBottom: number;
  carets: Box[];
  highlights: Box[];
  /** Where the browser's own caret stands: drawing moves it to ours. */
  nativeCaretTop: number | null;
};

/**
 * One step reads everything. A redraw replaces carets and highlights, so one
 * found in one step and measured in the next measures as an empty box, and a
 * count says nothing about which selection was drawn.
 */
const readDrawn = (
  page: Page,
  adapter: Adapter,
  { text, pageIndex = 0 }: Line,
): Promise<Drawn | null> =>
  page.evaluate(
    ({ caret, selection, wanted, index }) => {
      const boxOf = (target: Element | Range): Box => {
        const { left, top, right, bottom } = target.getBoundingClientRect();
        return { left, top, right, bottom };
      };
      const boxesOf = (selector: string): Box[] =>
        [...document.querySelectorAll(selector)].map(boxOf);
      const sheet = document.querySelectorAll(".layout-page")[index];
      const run = [...(sheet?.querySelectorAll("span") ?? [])].find(
        (element) => element.textContent === wanted,
      );
      const row = document.querySelector(".layout-table-row");
      if (!run || !row) return null;
      const native = document.getSelection();
      const range =
        native && native.rangeCount > 0 ? native.getRangeAt(0) : null;
      return {
        line: boxOf(run),
        rowBottom: boxOf(row).bottom,
        carets: boxesOf(caret),
        highlights: boxesOf(selection),
        nativeCaretTop:
          range && range.getClientRects().length > 0 ? boxOf(range).top : null,
      };
    },
    {
      caret: adapter.caret,
      selection: adapter.selection,
      wanted: text,
      index: pageIndex,
    },
  );

type DrawnWhenOptions = {
  line: Line;
  what: string;
  holds: (drawn: Drawn) => boolean;
};

/** Waits for a picture that can only follow the new selection; returns it. */
const drawnWhen = async (
  page: Page,
  adapter: Adapter,
  { line, what, holds }: DrawnWhenOptions,
): Promise<Drawn> => {
  const last: { drawn?: Drawn } = {};
  await expect
    .poll(async () => {
      const drawn = await readDrawn(page, adapter, line);
      if (!drawn || !holds(drawn)) return drawn;
      last.drawn = drawn;
      return what;
    })
    .toBe(what);
  if (!last.drawn) throw new TypeError(`Nothing was read for ${what}.`);
  return last.drawn;
};

const onlyCaret = ({ carets }: Drawn): Box | null => {
  const [caret, ...others] = carets;
  return caret && others.length === 0 && caret.bottom > caret.top
    ? caret
    : null;
};

const caretOn = (page: Page, adapter: Adapter, line: Line): Promise<Drawn> =>
  drawnWhen(page, adapter, {
    line,
    what: `a caret on ${line.text}`,
    holds: (drawn) => {
      const caret = onlyCaret(drawn);
      const middle = (drawn.line.top + drawn.line.bottom) / 2;
      return caret !== null && caret.top < middle && caret.bottom > middle;
    },
  });

/** The height of the caret once it stands under a line. */
const caretHeightUnder = async (
  page: Page,
  adapter: Adapter,
  line: Line,
): Promise<number> => {
  const caret = onlyCaret(
    await drawnWhen(page, adapter, {
      line,
      what: `a caret under ${line.text}`,
      holds: (drawn) => (onlyCaret(drawn)?.top ?? 0) >= drawn.line.bottom,
    }),
  );
  if (!caret) throw new TypeError("The caret is not drawn.");
  return caret.bottom - caret.top;
};

/**
 * A caret its row cuts off. The same draw that leaves it out moves the native
 * caret to the row's edge, so a caret not drawn yet does not pass for it.
 */
const caretCutOff = (page: Page, adapter: Adapter): Promise<Drawn> =>
  drawnWhen(page, adapter, {
    line: { text: "E000" },
    what: "no caret, and the native one at the row's edge",
    holds: ({ carets, nativeCaretTop, rowBottom }) =>
      carets.length === 0 &&
      nativeCaretTop !== null &&
      Math.abs(nativeCaretTop - rowBottom) <= 2,
  });

const highlightOver = (
  page: Page,
  adapter: Adapter,
  line: Line,
): Promise<Drawn> =>
  drawnWhen(page, adapter, {
    line,
    what: `a highlight over all of ${line.text}`,
    holds: (drawn) =>
      drawn.highlights.some(
        (box) =>
          box.left <= drawn.line.left + 1 &&
          box.right >= drawn.line.right - 1 &&
          box.top < drawn.line.bottom &&
          box.bottom > drawn.line.top,
      ),
  });

/**
 * Selects from a hidden line up to the start of the first one. Only the last
 * step highlights all of the first line, so that shows the whole selection is
 * drawn; ending on a hidden line would show nothing new.
 */
const selectUpFromHiddenLine = async (
  page: Page,
  adapter: Adapter,
  lines: number,
): Promise<Drawn> => {
  await page.keyboard.press("End");
  for (let step = 0; step < lines; step++) {
    await page.keyboard.press("ArrowDown");
  }
  await caretCutOff(page, adapter);
  for (let step = 0; step < lines; step++) {
    await page.keyboard.press("Shift+ArrowUp");
  }
  await page.keyboard.press("Shift+Home");
  return highlightOver(page, adapter, { text: "E000" });
};

const belowRow = ({ highlights, rowBottom }: Drawn): Box[] =>
  highlights.filter((box) => box.bottom > rowBottom + 1);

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

for (const adapter of adapters) {
  test(`selecting through an exact-height row highlights nothing below it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, adapter, { table: EXACT_ROW, first: "E000" });
    const drawn = await selectUpFromHiddenLine(page, adapter, LINES.length - 1);
    expect(belowRow(drawn)).toEqual([]);
  });

  test(`a caret on a line an exact-height row hides is not drawn below it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, adapter, { table: EXACT_ROW, first: "E000" });
    await page.keyboard.press("Home");
    await page.keyboard.press("ArrowRight");
    for (const _ of LINES.slice(1, 4)) {
      await page.keyboard.press("ArrowDown");
    }
    await caretCutOff(page, adapter);
    // Typing proves which line the caret is on.
    await page.keyboard.type("Q");
    await expect
      .poll(() =>
        page.evaluate(
          () => globalThis.__folioCanonical?.snapshot()?.text ?? "",
        ),
      )
      .toContain("EQ003");
    // Another step shows that the caret was drawn again after the typing.
    await page.keyboard.press("ArrowDown");
    await caretCutOff(page, adapter);
  });

  test(`selecting text in a nested table highlights it [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, adapter, { table: NESTED, first: "NESTED" });
    await page.keyboard.press("Home");
    await page.keyboard.press("Shift+End");
    await highlightOver(page, adapter, { text: "NESTED" });
  });

  for (const zoom of [0.5, 1.5]) {
    test(`an exact-height row cuts its highlight and caret at ${zoom * 100}% zoom [${adapter.name}]`, async ({
      page,
    }) => {
      await open(page, adapter, { table: EXACT_ROW, first: "E000" });
      await setZoom(page, zoom);
      expect(belowRow(await selectUpFromHiddenLine(page, adapter, 2))).toEqual(
        [],
      );
    });

    test(`an empty line's caret scales with the page at ${zoom * 100}% zoom [${adapter.name}]`, async ({
      page,
    }) => {
      const above = { text: "ABOVE" };
      await open(page, adapter, { table: EMPTY_LINE, first: above.text });
      await page.keyboard.press("ArrowDown");
      const unzoomed = await caretHeightUnder(page, adapter, above);

      await setZoom(page, zoom);
      await page.keyboard.press("ArrowUp");
      await caretOn(page, adapter, above);
      await page.keyboard.press("ArrowDown");
      const zoomed = await caretHeightUnder(page, adapter, above);
      expect(Math.abs(zoomed - unzoomed * zoom)).toBeLessThan(1);
    });
  }

  test(`the caret shows on each page of a split row [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, adapter, { table: SPLIT_ROW, first: "S000" });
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
    await caretOn(page, adapter, { pageIndex: 0, text: last });

    await page.keyboard.press("ArrowDown");
    await caretOn(page, adapter, { pageIndex: 1, text: next });
  });

  test(`a row that cuts only space leaves the caret and highlight whole [${adapter.name}]`, async ({
    page,
  }) => {
    await open(page, adapter, { table: CUT_SPACE, first: "WHOLE" });
    await page.keyboard.press("Home");
    await page.keyboard.press("Shift+End");
    const { highlights, line } = await highlightOver(page, adapter, {
      text: "WHOLE",
    });
    expect(
      highlights.map(({ top, bottom }) => [
        Math.round(top - line.top),
        Math.round(bottom - line.bottom),
      ]),
    ).toEqual([[0, 0]]);
  });
}
