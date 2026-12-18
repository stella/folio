import { expect, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import { readCellClipRect } from "../support/cellClipInset";

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

const lines = (prefix: string, count: number, lineTwips: number): string =>
  Array.from(
    { length: count },
    (_, index) =>
      `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${String(lineTwips)}" w:lineRule="exact"/></w:pPr><w:r><w:rPr><w:sz w:val="16"/></w:rPr><w:t>${prefix}${String(index).padStart(3, "0")}</w:t></w:r></w:p>`,
  ).join("");

const cell = (content: string, properties = "") =>
  `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;

/**
 * One row taller than a page. 263 and 347 twips are prime, so its cells' lines
 * share no bottom before 91,261 twips, far past the bottom of any page.
 */
const tallRow = (left: number, right: number): string =>
  `<w:tr>${cell(lines("A", left, 263))}${cell(lines("B", right, 347))}</w:tr>`;

/**
 * A vertically merged cell taller than a page beside four short rows: the rows
 * break across pages as one band, and the merged cell's lines carry on.
 */
const mergedRows = (merged: number, side: number): string =>
  Array.from(
    { length: 4 },
    (_, row) =>
      `<w:tr>${cell(row === 0 ? lines("A", merged, 263) : "<w:p/>", `<w:vMerge${row === 0 ? ' w:val="restart"' : ""}/>`)}${cell(lines("B", side, 347).replaceAll(">B", `>B${String(row)}`))}</w:tr>`,
  ).join("");

const documentWith = async (rows: string): Promise<Buffer> => {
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
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${rows}</w:tbl><w:p><w:r><w:t>TAIL</w:t></w:r></w:p></w:body></w:document>`,
  );
  return Buffer.from(await zip.generate());
};

type Seen = { text: string; page: number; whole: boolean; visible: boolean };

/** An element between a line and its page, as the browser lays it out. */
type Owner = {
  readonly clipPath: string;
  readonly overflowY: string;
  /** Its border box, exact to the sub-pixel. */
  readonly top: number;
  readonly bottom: number;
  readonly width: number;
  readonly height: number;
  /** Whether it or any element above it, up to the root, is transformed or zoomed. */
  readonly transformed: boolean;
};

type PaintedLine = {
  readonly text: string;
  readonly page: number;
  readonly top: number;
  readonly bottom: number;
  readonly height: number;
  readonly pageTop: number;
  readonly pageBottom: number;
  /** Nearest first. The scroller outside the page only hides what is out of view. */
  readonly owners: readonly Owner[];
};

/** Every line text, on the page it is painted on, with what may clip it. */
const paintedLineBoxes = (page: Page): Promise<PaintedLine[]> =>
  page.evaluate(() => {
    const found: PaintedLine[] = [];
    const pages = [...document.querySelectorAll<HTMLElement>(".layout-page")];
    const flat = (element: Element): boolean => {
      const style = getComputedStyle(element);
      return (
        style.transform === "none" &&
        style.scale === "none" &&
        style.rotate === "none" &&
        style.translate === "none" &&
        style.zoom === "1"
      );
    };
    for (const [index, pageElement] of pages.entries()) {
      const walker = document.createTreeWalker(
        pageElement,
        NodeFilter.SHOW_TEXT,
      );
      const pageBox = pageElement.getBoundingClientRect();
      // The editor zooms by scaling a wrapper above the page.
      const pageAndAbove: Element[] = [];
      for (
        let element: Element | null = pageElement;
        element;
        element = element.parentElement
      ) {
        pageAndAbove.push(element);
      }
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = (node.textContent ?? "").trim();
        if (!/^(?:A|B\d?)\d{3}$/u.test(text)) continue;
        const range = document.createRange();
        range.selectNodeContents(node);
        const box = range.getBoundingClientRect();
        const chain: HTMLElement[] = [];
        for (
          let owner = node.parentElement;
          owner && owner !== pageElement;
          owner = owner.parentElement
        ) {
          chain.push(owner);
        }
        const owners = chain.map((owner, at): Owner => {
          const style = getComputedStyle(owner);
          const rect = owner.getBoundingClientRect();
          return {
            clipPath: style.clipPath,
            overflowY: style.overflowY,
            top: rect.top,
            bottom: rect.bottom,
            width: rect.width,
            height: rect.height,
            transformed: ![...chain.slice(at), ...pageAndAbove].every(flat),
          };
        });
        found.push({
          text,
          page: index,
          top: box.top,
          bottom: box.bottom,
          height: box.height,
          pageTop: pageBox.top,
          pageBottom: pageBox.bottom,
          owners,
        });
      }
    }
    return found;
  });

/** Every line text, on the page it is painted on, and how much of it shows. */
const paintedLines = async (page: Page): Promise<Seen[]> =>
  (await paintedLineBoxes(page)).map((line) => {
    let top = Math.max(line.top, line.pageTop);
    let bottom = Math.min(line.bottom, line.pageBottom);
    for (const owner of line.owners) {
      if (owner.clipPath !== "none") {
        // An inset reads the element's own box; a transform would move it.
        if (owner.transformed) {
          throw new TypeError(
            `A clipped element above ${line.text} is transformed or zoomed`,
          );
        }
        const kept = readCellClipRect(owner.clipPath, owner);
        top = Math.max(top, owner.top + kept.top);
        bottom = Math.min(bottom, owner.top + kept.bottom);
      }
      if (owner.overflowY !== "visible") {
        top = Math.max(top, owner.top);
        bottom = Math.min(bottom, owner.bottom);
      }
    }
    const shown = bottom - top;
    return {
      text: line.text,
      page: line.page,
      visible: shown > 0.5,
      whole: shown >= line.height - 0.5,
    };
  });

for (const [painter, url] of [
  ["the default painter", "/?session=canonical"],
  ["the display-list painter", "/?session=canonical&pageRenderer=display-list"],
] as const) {
  test(`a row whose cells share no line boundary shows every line once, on ${painter}`, async ({
    page,
  }) => {
    const left = 200;
    const right = 150;
    await page.goto(url);
    await page.locator("#file-input").setInputFiles({
      name: "row-break.docx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: await documentWith(tallRow(left, right)),
    });
    await expect(page.locator(".layout-page").last()).toContainText("TAIL", {
      timeout: 30_000,
    });
    const painted = await paintedLines(page);
    expect(new Set(painted.map(({ page: at }) => at)).size).toBeGreaterThan(1);
    const expected = [
      ...Array.from(
        { length: left },
        (_, index) => `A${String(index).padStart(3, "0")}`,
      ),
      ...Array.from(
        { length: right },
        (_, index) => `B${String(index).padStart(3, "0")}`,
      ),
    ];
    const shownWhole = painted.filter(({ whole }) => whole);
    expect(
      expected.filter((text) => !shownWhole.some((line) => line.text === text)),
      "every line shows whole somewhere",
    ).toEqual([]);
    expect(
      shownWhole
        .map(({ text }) => text)
        .filter((text, index, all) => all.indexOf(text) !== index),
      "no line shows twice",
    ).toEqual([]);
    expect(
      painted.filter(({ visible, whole }) => visible && !whole),
      "no line is cut",
    ).toEqual([]);
  });
}

for (const [painter, url] of [
  ["the default painter", "/?session=canonical"],
  ["the display-list painter", "/?session=canonical&pageRenderer=display-list"],
] as const) {
  test(`a vertically merged cell taller than a page shows every line once and takes a click, on ${painter}`, async ({
    page,
  }) => {
    const merged = 150;
    const side = 3;
    await page.goto(url);
    await page.locator("#file-input").setInputFiles({
      name: "merged-row-break.docx",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: await documentWith(mergedRows(merged, side)),
    });
    await expect(page.locator(".layout-page").last()).toContainText("TAIL", {
      timeout: 30_000,
    });
    const painted = await paintedLines(page);
    const mergedPages = new Set(
      painted
        .filter(({ text, whole }) => whole && text.startsWith("A"))
        .map(({ page: at }) => at),
    );
    expect(mergedPages.size).toBeGreaterThan(1);
    const expected = [
      ...Array.from(
        { length: merged },
        (_, index) => `A${String(index).padStart(3, "0")}`,
      ),
      ...Array.from({ length: 4 }, (_value, row) =>
        Array.from(
          { length: side },
          (_, index) => `B${String(row)}${String(index).padStart(3, "0")}`,
        ),
      ).flat(),
    ];
    const shownWhole = painted.filter(({ whole }) => whole);
    expect(
      expected.filter((text) => !shownWhole.some((line) => line.text === text)),
      "every line shows whole somewhere",
    ).toEqual([]);
    expect(
      shownWhole
        .map(({ text }) => text)
        .filter((text, index, all) => all.indexOf(text) !== index),
      "no line shows twice",
    ).toEqual([]);
    expect(
      painted.filter(({ visible, whole }) => visible && !whole),
      "no line is cut",
    ).toEqual([]);

    // A click on a merged line the next page carries lands in the merged cell.
    const target = shownWhole.find(
      ({ text, page: at }) =>
        text.startsWith("A") && at === Math.max(...mergedPages),
    );
    if (!target) throw new TypeError("No merged line on a later page.");
    const box = await page.evaluate((text) => {
      const walker = document.createTreeWalker(
        document.querySelectorAll(".layout-page")[0]?.parentElement ??
          document.body,
        NodeFilter.SHOW_TEXT,
      );
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        if ((node.textContent ?? "").trim() !== text) continue;
        node.parentElement?.scrollIntoView({ block: "center" });
        const range = document.createRange();
        range.selectNodeContents(node);
        const { left, top, width, height } = range.getBoundingClientRect();
        return { x: left + width / 2, y: top + height / 2 };
      }
      return null;
    }, target.text);
    if (!box) throw new TypeError(`${target.text} is not painted.`);
    await page.mouse.click(box.x, box.y);
    await page.keyboard.type("Q");
    const text = await page.evaluate(
      () => globalThis.__folioCanonical?.snapshot()?.text ?? "",
    );
    expect(
      text.match(/A\d*Q\d*/u)?.[0]?.replace("Q", ""),
      "the typed letter lands inside the clicked merged line",
    ).toBe(target.text);
  });
}
