import { afterAll, beforeAll, expect, test } from "bun:test";
import { EditorState } from "prosemirror-state";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import { convertHeaderFooterPmDocToContent } from "../layout-bridge/convert/headerFooterLayout";
import { DISPLAY_MODES } from "../managers/EditorModeManager";
import { schema } from "../prosemirror/schema";
import {
  headerFooterSelectionForPaint,
  resolveHeaderFooterSelectionGeometry,
} from "./HeaderFooterSelectionOverlay";

let release: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  release = acquireHarnessDom();
});
afterAll(() => release());

for (const kind of ["header", "footer"] as const) {
  for (const edge of ["leading", "trailing"] as const) {
    test(`${kind} caret follows the painted run at a collapsed ${edge} edge`, () => {
      const pages = document.createElement("div");
      pages.getBoundingClientRect = () => new DOMRect(10, 20, 600, 900);
      for (const number of [1, 2]) {
        const page = document.createElement("div");
        page.className = "layout-page";
        page.dataset["pageNumber"] = String(number);
        // Painted at twice its own size.
        page.style.height = "200px";
        page.getBoundingClientRect = () =>
          new DOMRect(10, 20 + (number - 1) * 400, 600, 400);
        const slot = document.createElement("div");
        slot.className = `layout-page-${kind}`;
        slot.dataset["rid"] = "shared";
        const line = document.createElement("div");
        line.className = "layout-line";
        const y = number * 200;
        line.getBoundingClientRect = () => new DOMRect(30, y, 400, 50);
        Object.defineProperty(line, "offsetWidth", { value: 200 });
        const run = document.createElement("span");
        const spaces = document.createElement("span");
        const leading = edge === "leading";
        run.dataset["pmStart"] = leading ? "5" : "1";
        run.dataset["pmEnd"] = leading ? "7" : "3";
        run.getBoundingClientRect = () => new DOMRect(40, y + 4, 60, 32);
        spaces.dataset["pmStart"] = "3";
        spaces.dataset["pmEnd"] = "5";
        spaces.dataset["collapsedSpaceAdvance"] = "4";
        spaces.setAttribute(`data-collapsed-${edge}-spaces`, "true");
        spaces.getBoundingClientRect = () =>
          new DOMRect(leading ? 40 : 100, y + 36, 0, 0);
        line.append(...(leading ? [spaces, run] : [run, spaces]));
        if (!leading) {
          const next = document.createElement("span");
          next.dataset["pmStart"] = "5";
          next.dataset["pmEnd"] = "7";
          next.dataset["collapsedSpaceAdvance"] = "3";
          next.dataset["collapsedTrailingSpaces"] = "true";
          next.getBoundingClientRect = spaces.getBoundingClientRect;
          line.append(next);
        }
        slot.append(line);
        page.append(slot);
        pages.append(page);
      }

      const root = document.createElement("div");
      root.dataset["folioScroll"] = "";
      Object.defineProperty(root, "clientHeight", { value: 100 });
      root.getBoundingClientRect = () => new DOMRect(10, 380, 600, 100);
      root.append(pages);
      for (const [index, slot] of pages
        .querySelectorAll<HTMLElement>("[data-rid]")
        .entries()) {
        slot.getBoundingClientRect = () =>
          new DOMRect(30, (index + 1) * 200, 400, 50);
      }
      const positions =
        edge === "leading" ? [15, 15, 15] : [45, 49, 53, 56, 59];
      for (const [offset, x] of positions.entries()) {
        const pos = 3 + offset;
        const selection = {
          kind,
          rId: "shared",
          from: pos,
          to: pos,
          pageNumber: 2,
        };
        const geometry = resolveHeaderFooterSelectionGeometry(pages, selection);
        expect(
          resolveHeaderFooterSelectionGeometry(pages, {
            kind,
            rId: "shared",
            from: pos,
            to: pos,
          }),
        ).toEqual(geometry);
        expect(
          resolveHeaderFooterSelectionGeometry(pages, {
            ...selection,
            pageNumber: 3,
          }).caret,
        ).toBeNull();
        expect(geometry).toEqual({
          caret: {
            x,
            y: 192,
            height: 16,
          },
          ranges: [],
        });
      }
    });
  }
}

test("only the focused editable story paints a caret while ranges survive blur", () => {
  const selection = { kind: "header", rId: "shared", from: 1, to: 1 } as const;
  const range = { ...selection, to: 3 };
  const state = EditorState.create({ schema });
  for (const editable of [true, false])
    for (const focused of [true, false]) {
      const view = { editable, hasFocus: () => focused, state };
      expect(headerFooterSelectionForPaint(selection, view, "all-markup")).toBe(
        editable && focused ? selection : null,
      );
      expect(headerFooterSelectionForPaint(range, view, "all-markup")).toBe(
        range,
      );
    }
  expect(
    headerFooterSelectionForPaint(selection, null, "all-markup"),
  ).toBeNull();
});

test("every caret of a header shows in the paragraph its view paints", () => {
  // The first paragraph mark and the text after it are deleted, so the final
  // views join the paragraphs and hide the caret's own place.
  const doc = schema.node("doc", null, [
    schema.node(
      "paragraph",
      { pPrMark: { kind: "del", info: { id: 1, author: "Reviewer" } } },
      [
        schema.text("first"),
        schema.text(" gone", [schema.mark("deletion", { revisionId: 2 })]),
      ],
    ),
    schema.node("paragraph", null, [
      schema.text("dropped ", [schema.mark("deletion", { revisionId: 3 })]),
      schema.text("second"),
      schema.text(" new", [schema.mark("insertion", { revisionId: 4 })]),
    ]),
  ]);
  const view = {
    editable: true,
    hasFocus: () => true,
    state: EditorState.create({ doc }),
  };
  for (const markupView of DISPLAY_MODES) {
    const content = convertHeaderFooterPmDocToContent(
      doc,
      600,
      {
        section: "header",
        pageSize: { w: 816, h: 1056 },
        margins: {
          top: 96,
          right: 96,
          bottom: 96,
          left: 96,
          header: 48,
          footer: 48,
        },
      },
      { markupView, measureBlocks: () => [] },
    );
    // Each painted paragraph on a line of its own, 100px apart.
    const pages = document.createElement("div");
    const slot = document.createElement("div");
    slot.className = "layout-page-header";
    slot.dataset["rid"] = "shared";
    const page = document.createElement("div");
    page.className = "layout-page";
    page.style.height = "400px";
    page.getBoundingClientRect = () => new DOMRect(0, 0, 600, 400);
    page.append(slot);
    pages.append(page);
    const paragraphs = (content?.blocks ?? []).filter(
      (block) => block.kind === "paragraph",
    );
    for (const [index, block] of paragraphs.entries()) {
      const paragraph = document.createElement("p");
      paragraph.className = "layout-paragraph";
      paragraph.dataset["pmStart"] = String(block.pmStart);
      paragraph.dataset["pmEnd"] = String(block.pmEnd);
      for (const run of block.runs) {
        const span = document.createElement("span");
        span.dataset["pmStart"] = String(run.pmStart);
        span.dataset["pmEnd"] = String(run.pmEnd);
        span.getBoundingClientRect = () =>
          new DOMRect(run.pmStart, (index + 1) * 100, 10, 20);
        paragraph.append(span);
      }
      slot.append(paragraph);
    }
    const lines = markupView === "all-markup" || markupView === "original";
    expect(paragraphs).toHaveLength(lines ? 2 : 1);
    let line = 0;
    doc.descendants((node, start) => {
      if (!node.isTextblock) return true;
      line = Math.min(line + 1, paragraphs.length);
      for (let offset = 0; offset <= node.content.size; offset++) {
        const from = start + 1 + offset;
        const selection = headerFooterSelectionForPaint(
          { kind: "header", rId: "shared", from, to: from },
          view,
          markupView,
        );
        if (selection === null) throw new Error("missing the focused caret");
        const { caret } = resolveHeaderFooterSelectionGeometry(
          pages,
          selection,
        );
        expect(caret?.y).toBe(line * 100);
        // Text hidden between "first" and "second" shows its caret after
        // "first", whichever of the two is nearer.
        if (!lines && from > 6 && from < 21) expect(caret?.x).toBe(11);
      }
      return false;
    });
  }
});
