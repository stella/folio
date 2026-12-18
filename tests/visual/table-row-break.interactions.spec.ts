import { expect, type Page, test } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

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

/** Every line text, on the page it is painted on, and how much of it shows. */
const paintedLines = (page: Page): Promise<Seen[]> =>
  page.evaluate(() => {
    /**
     * A computed `inset()` length in px: `Npx`, `P%` of `reference`, or a
     * `calc()` sum of those. Anything else throws, so an unread clip can never
     * pass for an absent one.
     */
    const insetPx = (value: string, reference: number): number => {
      const sum = /^calc\((.*)\)$/u.exec(value)?.[1] ?? value;
      let total = 0;
      let rest = sum.trim();
      let sign = 1;
      while (rest !== "") {
        const term = /^(-?[\d.]+(?:e[+-]?\d+)?)(px|%)\s*(?:([+-])\s*)?/u.exec(
          rest,
        );
        if (!term) throw new TypeError(`Unread inset length: ${value}`);
        const [matched, amount = "", unit, next] = term;
        const px = Number.parseFloat(amount);
        total += sign * (unit === "%" ? (px / 100) * reference : px);
        sign = next === "-" ? -1 : 1;
        rest = rest.slice(matched.length);
      }
      return total;
    };
    /** The four lengths of an `inset()`, split outside parentheses. */
    const insetArgs = (clipPath: string): string[] | undefined => {
      if (!clipPath.startsWith("inset(")) return undefined;
      const args: string[] = [];
      let depth = 0;
      let current = "";
      for (const char of clipPath.slice("inset(".length, -1)) {
        if (char === "(") depth += 1;
        if (char === ")") depth -= 1;
        if (char === " " && depth === 0) {
          if (current !== "") args.push(current);
          current = "";
        } else {
          current += char;
        }
      }
      if (current !== "") args.push(current);
      return args;
    };
    const seen: Seen[] = [];
    const pages = [...document.querySelectorAll<HTMLElement>(".layout-page")];
    for (const [index, pageElement] of pages.entries()) {
      const walker = document.createTreeWalker(
        pageElement,
        NodeFilter.SHOW_TEXT,
      );
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const text = (node.textContent ?? "").trim();
        if (!/^(?:A|B\d?)\d{3}$/u.test(text)) continue;
        const range = document.createRange();
        range.selectNodeContents(node);
        const box = range.getBoundingClientRect();
        const pageBox = pageElement.getBoundingClientRect();
        let top = Math.max(box.top, pageBox.top);
        let bottom = Math.min(box.bottom, pageBox.bottom);
        // What clips a line within its page. The scroller outside the page
        // only hides what is out of view.
        for (
          let owner = node.parentElement;
          owner && owner !== pageElement;
          owner = owner.parentElement
        ) {
          const style = getComputedStyle(owner);
          const clip = owner.getBoundingClientRect();
          const inset = insetArgs(style.clipPath);
          if (inset) {
            // Percentages of an inset read the element's own, untransformed box.
            const [above = "0px", , below = above] = inset;
            top = Math.max(top, clip.top + insetPx(above, owner.offsetHeight));
            bottom = Math.min(
              bottom,
              clip.bottom - insetPx(below, owner.offsetHeight),
            );
          } else if (style.clipPath !== "none") {
            throw new TypeError(`Unread clip-path: ${style.clipPath}`);
          }
          if (style.overflowY !== "visible") {
            top = Math.max(top, clip.top);
            bottom = Math.min(bottom, clip.bottom);
          }
        }
        const shown = bottom - top;
        seen.push({
          text,
          page: index,
          visible: shown > 0.5,
          whole: shown >= box.height - 0.5,
        });
      }
    }
    return seen;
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
