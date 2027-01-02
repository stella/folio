import { expect, type Locator, type Page } from "@playwright/test";

import { ZipArchive } from "@stll/docx-core/zip";

import { createEmptyDocx } from "../../packages/core/src/docx/rezip";
import { reactPort, vuePort } from "../parity/canonicalInteractionAssertions";
import { test } from "../parity/canonicalTest";
import { chooseMarkupView } from "../support/editorToolbar";
import { holdPrintFrame, readPageMargin } from "../support/marginLines";

/**
 * A changed paragraph has a line in the left margin of its page, in All Markup
 * and Simple Markup, on the screen and on paper: in the body, in a table, in
 * the header, the footer and the notes. No Markup and Original have none.
 */

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const STAMP = 'w:author="Reviewer" w:date="2026-01-01T00:00:00Z"';
const TWIPS_PER_PX = 15;

let revision = 0;
const text = (value: string) =>
  `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const changed = (value: string) => {
  revision += 2;
  return `${text(`${value} `)}<w:del w:id="${revision}" ${STAMP}><w:r><w:delText xml:space="preserve">old </w:delText></w:r></w:del><w:ins w:id="${revision + 1}" ${STAMP}>${text("new")}</w:ins>`;
};
const paragraph = (content: string, properties = "") =>
  `<w:p>${properties && `<w:pPr>${properties}</w:pPr>`}${content}</w:p>`;
const table = (rows: readonly string[][], rowProperties = "") => {
  const width = Math.floor(6000 / (rows[0]?.length ?? 1));
  const grid = (rows[0] ?? [])
    .map(() => `<w:gridCol w:w="${width}"/>`)
    .join("");
  const body = rows
    .map(
      (cells, index) =>
        `<w:tr>${index === 0 ? rowProperties : ""}${cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join("")}</w:tr>`,
    )
    .join("");
  return `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${body}</w:tbl>`;
};
const reference = (kind: "footnote" | "endnote") =>
  `<w:r><w:${kind}Reference w:id="1"/></w:r>`;
const notes = (kind: "footnote" | "endnote", content = changed(kind)) =>
  `<w:${kind}s xmlns:w="${W}"><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}><w:${kind} w:id="1">${paragraph(content)}</w:${kind}></w:${kind}s>`;

type DocumentOptions = {
  body: string;
  marginPx?: number;
  columns?: number;
  stories?: boolean;
  /** What the footnote holds, where it is not one short changed paragraph. */
  footnote?: string;
};

const STORY_PARTS = {
  header: `<w:hdr xmlns:w="${W}">${paragraph(changed("header"))}</w:hdr>`,
  footer: `<w:ftr xmlns:w="${W}">${table([[paragraph(text("plain")), paragraph(changed("footer cell"))]]).replace("</w:tblPr>", '<w:jc w:val="center"/></w:tblPr>')}${paragraph(changed("footer"))}</w:ftr>`,
  footnotes: notes("footnote"),
  endnotes: notes("endnote"),
};

const packageBytes = async ({
  body,
  marginPx = 96,
  columns = 1,
  stories = false,
  footnote,
}: DocumentOptions) => {
  const zip = await ZipArchive.read(await createEmptyDocx());
  const side = marginPx * TWIPS_PER_PX;
  const references = stories
    ? '<w:headerReference w:type="default" r:id="rIdheader"/><w:footerReference w:type="default" r:id="rIdfooter"/>'
    : "";
  zip.set(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr>${references}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="${side}" w:bottom="1440" w:left="${side}" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:num="${columns}" w:space="708"/></w:sectPr></w:body></w:document>`,
  );
  if (stories) {
    const names = Object.entries(STORY_PARTS);
    for (const [name, xml] of names) zip.set(`word/${name}.xml`, xml);
    if (footnote !== undefined)
      zip.set("word/footnotes.xml", notes("footnote", footnote));
    const add = async (path: string, entries: string, end: string) => {
      const part = (await zip.entry(path)?.text()) ?? "";
      zip.set(
        path,
        part.replace(end, () => `${entries}${end}`),
      );
    };
    await add(
      "[Content_Types].xml",
      names
        .map(
          ([name]) =>
            `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${name}+xml"/>`,
        )
        .join(""),
      "</Types>",
    );
    await add(
      "word/_rels/document.xml.rels",
      names
        .map(
          ([name]) =>
            `<Relationship Id="rId${name}" Type="${R}/${name}" Target="${name}.xml"/>`,
        )
        .join(""),
      "</Relationships>",
    );
  }
  return [...(await zip.generate({ compression: "store" }))];
};

const HOSTS = [
  { name: "React", port: reactPort },
  { name: "Vue", port: vuePort },
] as const;
type Host = (typeof HOSTS)[number];

const open = async (page: Page, host: Host, options: DocumentOptions) => {
  await holdPrintFrame(page);
  // A whole sheet in the window, also zoomed.
  await page.setViewportSize({ width: 1700, height: 2000 });
  await page.goto(`http://localhost:${host.port}/?session=canonical`);
  await page.waitForSelector(".layout-page");
  expect(
    await page.evaluate(
      (data) => globalThis.__folioCanonical?.loadAnySession(data),
      await packageBytes(options),
    ),
  ).toBe(true);
  await expect(page.locator(".layout-page").first()).toContainText("START");
};

const chooseView = async (page: Page, host: Host, view: string) => {
  if (view === "All Markup") return;
  if (host.name === "React") {
    await chooseMarkupView(page, view);
    return;
  }
  await page.locator(".review-controls__display").click();
  await page
    .locator(".review-controls__option", { hasText: view })
    .click({ force: true });
};

const print = async (page: Page) => {
  await page.evaluate(() =>
    globalThis.__folioPlayground?.getEditorRef()?.print(),
  );
  const frame = page.locator('iframe[data-printed="true"]');
  await expect(frame).toBeVisible({ timeout: 20_000 });
  return frame.contentFrame().locator(".layout-page");
};

/** Every changed paragraph of the sheet has its line, and nothing else has one. */
const expectLines = async (
  page: Page,
  sheet: Locator,
  { marginPx = 96, zoom = 1, atLeast = 1, label = "" } = {},
) => {
  const { changed: spans, lines, textLeft } = await readPageMargin(page, sheet);
  const seen = JSON.stringify({ lines, spans });
  expect(spans.length, `${label}: changed paragraphs`).toBeGreaterThanOrEqual(
    atLeast,
  );
  expect(lines.length, `${label}: ${seen}`).toBe(spans.length);
  for (const [index, line] of lines.entries()) {
    const span = spans[index];
    expect(Math.abs(line.top - (span?.top ?? 0)), seen).toBeLessThan(2.5);
    expect(Math.abs(line.bottom - (span?.bottom ?? 0)), seen).toBeLessThan(2.5);
    const left = Math.max(1, marginPx - 24) * zoom;
    expect(Math.abs(line.left - left), seen).toBeLessThan(2.5);
    expect(line.left, seen).toBeGreaterThanOrEqual(0);
    expect(line.left + 2 * zoom, seen).toBeLessThan(textLeft);
  }
};

const STORIES_BODY = [
  paragraph(
    `${text("START ")}${changed("body")}${reference("footnote")}${reference("endnote")}`,
  ),
  paragraph(text("plain")),
  table([
    [paragraph(text("plain cell")), paragraph(changed("second column"))],
    [
      `${paragraph(changed("one"))}${paragraph(text("plain"))}`,
      `${paragraph(changed("two"))}${paragraph(changed("three"))}`,
    ],
    [
      paragraph(text("plain cell")),
      `${table([[paragraph(text("plain")), paragraph(changed("nested"))]])}${paragraph("")}`,
    ],
  ]),
  paragraph(text("plain end")),
].join("");

for (const host of HOSTS) {
  for (const view of ["All Markup", "Simple Markup"]) {
    test(`changed paragraphs of every story have their line on screen and paper in ${view} [${host.name}]`, async ({
      page,
    }) => {
      await open(page, host, { body: STORIES_BODY, stories: true });
      await chooseView(page, host, view);
      const sheet = page.locator(".layout-page").first();
      if (view === "Simple Markup")
        await expect(sheet).not.toContainText("old");
      // Header, footer, footnote, endnote, body and three places in the table.
      await expectLines(page, sheet, { atLeast: 8, label: "screen" });
      const sheets = await print(page);
      await expectLines(page, sheets.first(), { atLeast: 8, label: "paper" });
    });
  }

  for (const view of ["No Markup", "Original"]) {
    test(`${view} has no line on screen and paper [${host.name}]`, async ({
      page,
    }) => {
      await open(page, host, { body: STORIES_BODY, stories: true });
      await chooseView(page, host, view);
      const sheet = page.locator(".layout-page").first();
      const hidden = view === "Original" ? "new" : "old";
      await expect(sheet).not.toContainText(hidden);
      expect((await readPageMargin(page, sheet)).lines).toEqual([]);
      const sheets = await print(page);
      expect((await readPageMargin(page, sheets.first())).lines).toEqual([]);
    });
  }

  test(`the line stands in the page margin beside two columns and right-to-left text [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, {
      columns: 2,
      body: [
        paragraph(text("START")),
        paragraph(changed("first column")),
        paragraph(changed("מימין לשמאל"), "<w:bidi/>"),
        paragraph(`<w:r><w:br w:type="column"/></w:r>${text("second")}`),
        ...Array.from({ length: 4 }, () => paragraph(text("plain"))),
        paragraph(changed("second column")),
      ].join(""),
    });
    await expectLines(page, page.locator(".layout-page").first(), {
      atLeast: 2,
      label: "screen",
    });
    const sheets = await print(page);
    await expectLines(page, sheets.first(), { atLeast: 2, label: "paper" });
  });

  test(`a change in turned text marks its whole cell [${host.name}]`, async ({
    page,
  }) => {
    await open(page, host, {
      body: [
        paragraph(text("START")),
        table([[paragraph(text("plain")), paragraph(changed("turned"))]])
          .replace(
            "<w:tr>",
            '<w:tr><w:trPr><w:trHeight w:val="2400"/></w:trPr>',
          )
          .replace(
            /<w:tcW(?!.*<w:tcW)[^>]*>/u,
            '$&<w:textDirection w:val="btLr"/>',
          ),
        paragraph(text("plain")),
      ].join(""),
    });
    for (const sheet of [
      page.locator(".layout-page").first(),
      (await print(page)).first(),
    ]) {
      const { lines } = await readPageMargin(page, sheet);
      const cell = await sheet
        .locator(".layout-table-cell")
        .last()
        .evaluate((element) => {
          const box = element.getBoundingClientRect();
          const top =
            element.closest(".layout-page")?.getBoundingClientRect().top ?? 0;
          return { top: box.top - top, bottom: box.bottom - top };
        });
      expect(lines).toHaveLength(1);
      expect(Math.abs((lines[0]?.top ?? 0) - cell.top)).toBeLessThan(2.5);
      expect(Math.abs((lines[0]?.bottom ?? 0) - cell.bottom)).toBeLessThan(2.5);
    }
  });

  for (const marginPx of [30, 20, 8]) {
    test(`the line stays on the sheet beside a ${marginPx}px margin [${host.name}]`, async ({
      page,
    }) => {
      await open(page, host, {
        marginPx,
        body: [
          paragraph(text("START")),
          paragraph(changed("body")),
          paragraph(text("plain")),
          table([[paragraph(text("plain")), paragraph(changed("cell"))]]),
          paragraph(text("plain")),
        ].join(""),
      });
      await expectLines(page, page.locator(".layout-page").first(), {
        marginPx,
        atLeast: 2,
        label: "screen",
      });
      const sheets = await print(page);
      await expectLines(page, sheets.first(), {
        marginPx,
        atLeast: 2,
        label: "paper",
      });
    });
  }

  test(`a change over a page break has its line on both pages [${host.name}]`, async ({
    page,
  }) => {
    const long = Array.from({ length: 260 }, () => "word").join(" ");
    await open(page, host, {
      body: [
        paragraph(text("START")),
        ...Array.from({ length: 24 }, () => paragraph(text("plain"))),
        paragraph(changed(long)),
        ...Array.from({ length: 16 }, () => paragraph(text("plain"))),
        table(
          [
            [paragraph(changed("repeated")), paragraph(text("plain"))],
            [paragraph(text("plain")), paragraph(changed(long + long))],
          ],
          "<w:trPr><w:tblHeader/></w:trPr>",
        ),
        paragraph(text("plain")),
      ].join(""),
    });
    await expect
      .poll(() => page.locator(".layout-page").count())
      .toBeGreaterThanOrEqual(3);
    const sheets = await print(page);
    for (const index of [0, 1, 2]) {
      await expectLines(page, sheets.nth(index), {
        label: `paper, page ${String(index + 1)}`,
      });
    }
  });
}

test("a changed note over two pages has its line on both", async ({ page }) => {
  const long = Array.from({ length: 900 }, () => "word").join(" ");
  await open(page, HOSTS[0], {
    stories: true,
    footnote: changed(long),
    body: [
      paragraph(text("START")),
      ...Array.from({ length: 24 }, () => paragraph(text("plain"))),
      paragraph(`${text("noted")}${reference("footnote")}`),
      ...Array.from({ length: 8 }, () => paragraph(text("plain"))),
    ].join(""),
  });
  const parts = page.locator(".layout-footnote-window");
  await expect.poll(() => parts.count()).toBeGreaterThanOrEqual(2);
  const sheets = await print(page);
  for (const index of [0, 1]) {
    // Header, note, and the footer with its table in one.
    await expectLines(page, sheets.nth(index), {
      atLeast: 3,
      label: `paper, page ${String(index + 1)}`,
    });
  }
});

test("a floating table, a hidden row and spaced cells have the line at the changed row", async ({
  page,
}) => {
  const rows = (name: string) => [
    [paragraph(text(`${name} first`)), paragraph(text("plain"))],
    [paragraph(text("plain")), paragraph(changed(name))],
    [paragraph(text("plain")), paragraph(text("plain"))],
  ];
  const withProperties = (xml: string, properties: string) =>
    xml.replace("<w:tblPr>", () => `<w:tblPr>${properties}`);
  await open(page, HOSTS[0], {
    body: [
      paragraph(text("START")),
      withProperties(
        table(rows("floating")),
        '<w:tblpPr w:leftFromText="141" w:rightFromText="141" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="2400" w:tblpY="300"/>',
      ),
      ...Array.from({ length: 8 }, () => paragraph(text("plain"))),
      table(
        [[paragraph(changed("unseen")), paragraph(text("x"))], ...rows("row")],
        "<w:trPr><w:hidden/></w:trPr>",
      ),
      paragraph(text("plain")),
      withProperties(
        table(rows("spaced")),
        '<w:tblCellSpacing w:w="120" w:type="dxa"/>',
      ),
      paragraph(text("plain")),
    ].join(""),
  });
  await chooseView(page, HOSTS[0], "Simple Markup");
  const sheet = page.locator(".layout-page").first();
  await expect(sheet).not.toContainText("old");
  for (const [label, shown] of [
    ["screen", sheet],
    ["paper", (await print(page)).first()],
  ] as const) {
    await expect(shown).not.toContainText("unseen");
    // The tables are what the case is about: floating beside text, and spaced.
    const [floating, , spaced] = await shown
      .locator(".layout-table")
      .evaluateAll((tables) =>
        tables.map((element) => {
          const rowTops = [
            ...element.querySelectorAll(".layout-table-cell"),
          ].map((cell) => cell.getBoundingClientRect().top);
          const box = element.getBoundingClientRect();
          const sheetLeft =
            element.closest(".layout-page")?.getBoundingClientRect().left ?? 0;
          return {
            left: box.left - sheetLeft,
            gapAbove: Math.min(...rowTops) - box.top,
          };
        }),
      );
    expect(floating?.left).toBeGreaterThan(200);
    expect(spaced?.gapAbove).toBeGreaterThan(4);
    expect((await readPageMargin(page, shown)).lines).toHaveLength(3);
    await expectLines(page, shown, { atLeast: 3, label });
  }
});

test("a table's lower edge is held the same with and without a change", async ({
  page,
}) => {
  await open(page, HOSTS[0], {
    body: [
      paragraph(text("START")),
      table([[paragraph(text("plain")), paragraph(text("plain"))]]),
      paragraph(text("below the plain table")),
      table([[paragraph(text("plain")), paragraph(changed("cell"))]]),
      paragraph(text("below the changed table")),
    ].join(""),
  });
  const edges = await page.locator(".layout-table").evaluateAll((tables) =>
    tables.map((element) => {
      const { left, bottom } = element.getBoundingClientRect();
      return [3, 2, 1, 0.5].map(
        (up) => document.elementFromPoint(left + 20, bottom - up)?.className,
      );
    }),
  );
  const held = Array.from({ length: 4 }, () =>
    expect.stringContaining("layout-table-edge-handle-bottom"),
  );
  expect(edges).toEqual([held, held]);
});

test("the line follows the zoom of the screen and is no part of the text", async ({
  page,
}) => {
  const host = HOSTS[0];
  await open(page, host, { body: STORIES_BODY, stories: true });
  const sheet = page.locator(".layout-page").first();
  await page.evaluate(() =>
    globalThis.__folioPlayground?.getEditorRef()?.setZoom(1.5),
  );
  await expect
    .poll(async () => (await sheet.boundingBox())?.width ?? 0)
    .toBeGreaterThan(1100);
  await expectLines(page, sheet, { zoom: 1.5, atLeast: 8, label: "zoomed" });
  const bars = await sheet.locator(".layout-review-bar").evaluateAll((all) =>
    all.map((bar) => {
      const { x, y, width, height } = bar.getBoundingClientRect();
      return {
        text: bar.textContent,
        readAloud: bar.getAttribute("aria-hidden") !== "true",
        selectable: getComputedStyle(bar).userSelect !== "none",
        pressed: document
          .elementsFromPoint(x + width / 2, y + height / 2)
          .includes(bar),
      };
    }),
  );
  expect(bars.length).toBeGreaterThanOrEqual(8);
  for (const bar of bars) {
    expect(bar).toEqual({
      text: "",
      readAloud: false,
      selectable: false,
      pressed: false,
    });
  }
});
