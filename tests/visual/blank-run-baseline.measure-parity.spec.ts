/**
 * A tab or a run of breaking spaces gives its line no height, so the painted
 * line must seat its text where a line without that blank does, while the
 * blank keeps its advance and stays selectable at its place.
 */

import { expect, type Page, test } from "@playwright/test";

import { createDocx } from "../../packages/core/src/docx/rezip";
import type { Document, Run } from "../../packages/core/src/types/document";
import { createEmptyDocument } from "../../packages/core/src/utils/createDocument";
import type { DocxEditorRef } from "../../packages/react/src/components/DocxEditor.props";

declare global {
  var __folioPlayground:
    { getEditorRef: () => DocxEditorRef | null } | undefined;
}

const TEXT_HALF_POINTS = 20;
const MAX_BASELINE_DRIFT_PX = 0.5;

const runOf = (
  content: Run["content"],
  fontSize: number,
  underline = false,
): Run => ({
  type: "run",
  formatting: {
    fontFamily: { ascii: "Arial", hAnsi: "Arial" },
    fontSize,
    fontSizeCs: fontSize,
    ...(underline ? { underline: { style: "single" as const } } : {}),
  },
  content,
});
const text = (value: string, fontSize = TEXT_HALF_POINTS, underline = false) =>
  runOf([{ type: "text", text: value }], fontSize, underline);

const blankLines = (fontSize: number): Record<string, Run[]> => ({
  middle: [text("alpha"), text(" ", fontSize), text("beta")],
  underlined: [text("alpha"), text("   ", fontSize, true), text("beta")],
  "run edge": [text("alpha "), text(" ", fontSize), text(" beta")],
  "line end": [text("alpha beta"), text("  ", fontSize)],
  // The capitals fit a line of their own, not the one the text began.
  "wrapped run": [
    text("alpha"),
    text(` ${"W".repeat(960 / fontSize)}`, fontSize),
  ],
  tab: [text("alpha"), runOf([{ type: "tab" }], fontSize), text("beta")],
  "before a break": [
    text("alpha"),
    text(" ", fontSize),
    runOf([{ type: "break" }], fontSize),
    text("beta"),
  ],
});

const openDocument = async (page: Page, source: Document) => {
  await page.goto("/?session=canonical&file=sample.docx&pageRenderer=legacy");
  await page.waitForSelector(".layout-page");
  await page.evaluate(
    async (bytes) => {
      const editor = globalThis.__folioPlayground?.getEditorRef();
      if (!editor) throw new TypeError("Missing the editor");
      await editor.loadDocumentBuffer(new Uint8Array(bytes));
    },
    [...new Uint8Array(await createDocx(source))],
  );
  await page.evaluate(async () => {
    await document.fonts.ready;
  });
  return page.locator(".layout-page-content .layout-paragraph");
};

for (const pointSize of [10, 20, 40]) {
  test(`legacy: a ${pointSize} pt blank leaves the text on its baseline`, async ({
    page,
  }) => {
    const source = createEmptyDocument({ initialText: "alpha" });
    const first = source.package.document.content.at(0);
    if (first?.type !== "paragraph") throw new TypeError("Expected paragraph");
    const cases = blankLines(pointSize * 2);
    source.package.document.content = [
      { ...first, content: [text("alpha beta")] },
      ...Object.values(cases).map((content) => ({ ...first, content })),
    ];

    const paragraphs = await openDocument(page, source);
    await expect(paragraphs).toHaveCount(Object.keys(cases).length + 1);

    const lines = await paragraphs.evaluateAll((elements) =>
      elements.map((element) => {
        const line = element.querySelector<HTMLElement>(".layout-line");
        const alpha = line?.querySelector<HTMLElement>(".layout-run-text");
        if (!line || !alpha) throw new TypeError("Missing the first line");
        const box = line.getBoundingClientRect();
        const range = document.createRange();
        range.selectNodeContents(line);
        const paintedWidth = range.getBoundingClientRect().width;
        const blanks = [
          ...line.querySelectorAll<HTMLElement>(
            ".layout-run-text, .layout-run-tab",
          ),
        ]
          .filter(({ textContent }) => (textContent ?? "").trim() === "")
          .map((blank) => {
            const { top, bottom } = blank.getBoundingClientRect();
            return { top: top - box.top, bottom: bottom - box.top };
          })
          .filter(({ top, bottom }) => bottom > top);
        // An empty inline block sits on the baseline of the text it follows.
        const probe = document.createElement("span");
        probe.style.display = "inline-block";
        alpha.append(probe);
        const baseline = probe.getBoundingClientRect().bottom - box.top;
        probe.remove();
        return {
          baseline,
          blanks,
          height: box.height,
          measuredWidth: Number(line.dataset["measuredWidth"]),
          paintedWidth,
        };
      }),
    );
    const plain = lines.at(0);
    if (plain === undefined) throw new TypeError("Missing the plain line");
    for (const [index, name] of Object.keys(cases).entries()) {
      const line = lines.at(index + 1);
      if (line === undefined) throw new TypeError(`Missing line: ${name}`);
      expect(line.height, `${name}: height`).toBeCloseTo(plain.height, 1);
      expect(
        Math.abs(line.baseline - plain.baseline),
        `${name}: baseline`,
      ).toBeLessThan(MAX_BASELINE_DRIFT_PX);
      for (const blank of line.blanks) {
        expect(blank.top, `${name}: selection top`).toBeLessThan(
          plain.baseline,
        );
        expect(blank.bottom, `${name}: selection bottom`).toBeGreaterThan(
          plain.baseline,
        );
      }
    }
    for (const line of lines.slice(1, 3)) {
      expect(Math.abs(line.paintedWidth - line.measuredWidth)).toBeLessThan(1);
    }
  });
}

const RIGHT_EDGE_TWIPS = 9360;

const TAB_ONLY = {
  "inline leader": { position: 3000, leader: "underscore" },
  "inline underline": { position: 3000, leader: "none" },
  "flex leader": { position: RIGHT_EDGE_TWIPS, leader: "underscore" },
  "flex dots": { position: RIGHT_EDGE_TWIPS, leader: "dot" },
  "flex underline": { position: RIGHT_EDGE_TWIPS, leader: "none" },
} as const;

for (const pointSize of [10, 20, 40]) {
  test(`legacy: a line of one ${pointSize} pt tab keeps the baseline of its mark`, async ({
    page,
  }) => {
    const source = createEmptyDocument({ initialText: "alpha" });
    const first = source.package.document.content.at(0);
    if (first?.type !== "paragraph") throw new TypeError("Expected paragraph");
    const runProperties = text("").formatting;
    const singleSpacing = {
      lineSpacing: 240,
      lineSpacingRule: "auto",
    } as const;
    source.package.document.content = [
      {
        ...first,
        formatting: { ...first.formatting, ...singleSpacing },
        content: [text("alpha")],
      },
      ...Object.values(TAB_ONLY).map(({ position, leader }) => ({
        ...first,
        formatting: {
          ...first.formatting,
          ...singleSpacing,
          ...(runProperties ? { runProperties } : {}),
          tabs: [
            {
              position,
              alignment:
                position === RIGHT_EDGE_TWIPS
                  ? ("right" as const)
                  : ("left" as const),
              leader,
            },
          ],
        },
        content: [runOf([{ type: "tab" }], pointSize * 2, leader === "none")],
      })),
    ];
    const paragraphs = await openDocument(page, source);
    await expect(paragraphs).toHaveCount(Object.keys(TAB_ONLY).length + 1);

    const lines = await paragraphs.evaluateAll((elements) =>
      elements.map((element) => {
        const line = element.querySelector<HTMLElement>(".layout-line");
        const seat = line?.querySelector<HTMLElement>(
          ".layout-run-tab > span, .layout-run-tab, .layout-run-text",
        );
        const tab = line?.querySelector<HTMLElement>(".layout-run-tab");
        if (!line || !seat) throw new TypeError("Missing the first line");
        const box = line.getBoundingClientRect();
        const probe = document.createElement("span");
        probe.style.display = "inline-block";
        (tab?.querySelector("span") ?? seat).prepend(probe);
        const baseline = probe.getBoundingClientRect().bottom - box.top;
        probe.remove();
        return {
          baseline,
          height: box.height,
          layout: getComputedStyle(line).display,
          tabWidth: tab?.getBoundingClientRect().width ?? 0,
        };
      }),
    );
    const plain = lines.at(0);
    if (plain === undefined) throw new TypeError("Missing the plain line");
    for (const [index, name] of Object.keys(TAB_ONLY).entries()) {
      const line = lines.at(index + 1);
      if (line === undefined) throw new TypeError(`Missing line: ${name}`);
      expect(line.layout, name).toBe(
        name.startsWith("flex") ? "flex" : "block",
      );
      expect(line.height, `${name}: height`).toBeCloseTo(plain.height, 1);
      expect(
        Math.abs(line.baseline - plain.baseline),
        `${name}: baseline`,
      ).toBeLessThan(MAX_BASELINE_DRIFT_PX);
      expect(line.tabWidth, `${name}: width`).toBeGreaterThan(150);
    }
  });
}
