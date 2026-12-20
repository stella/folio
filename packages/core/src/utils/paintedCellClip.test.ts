import { afterAll, beforeAll, describe, expect, test } from "bun:test";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  getCaretPositionFromDom,
  type PaintedCaret,
  resolvePaintedCaret,
} from "../layout-bridge/dom/clickToPositionDom";
import { scrollPagesToPmPosition } from "../paged-layout/scrollToPmPosition";
import { resolveSidebarItemPositions } from "../render-dom/resolveSidebarItemPositions";
import {
  clipCaret,
  createPaintedClipReader,
  shownPart,
  writePaintedCellClip,
} from "./paintedCellClip";

let releaseDom: ReturnType<typeof acquireHarnessDom>;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());

type Box = { left: number; top: number; width: number; height: number };

/** Places an element on a page at `scale` and counts how often it is measured. */
const placed = (element: HTMLElement, box: Box, scale = 1) => {
  const reads = { count: 0 };
  element.getBoundingClientRect = () => {
    reads.count++;
    return new DOMRect(box.left, box.top, box.width, box.height);
  };
  Object.defineProperty(element, "offsetHeight", {
    value: box.height / scale,
  });
  return reads;
};

type CellOptions = {
  box: Box;
  holder?: HTMLElement;
  clip?: Parameters<typeof writePaintedCellClip>[1];
  scale?: number;
};

const paintCell = ({ box, holder, clip, scale }: CellOptions) => {
  const cell = document.createElement("div");
  const content = document.createElement("div");
  const run = document.createElement("span");
  content.append(run);
  cell.append(content);
  holder?.append(cell);
  if (clip) writePaintedCellClip(content, clip);
  return { content, run, reads: placed(cell, box, scale) };
};

const CELL: Box = { left: 100, top: 200, width: 80, height: 40 };
const UPRIGHT = { band: { top: 2, bottom: 38 }, content: "upright" } as const;

describe("createPaintedClipReader", () => {
  test("a cell that cuts nothing is not measured", () => {
    const { run, reads } = paintCell({ box: CELL });

    expect(createPaintedClipReader()(run)).toBeUndefined();
    expect(reads.count).toBe(0);
  });

  test("a cutting cell is measured once for all of its text", () => {
    const { run, content, reads } = paintCell({ box: CELL, clip: UPRIGHT });
    const clipOf = createPaintedClipReader();

    expect([clipOf(run), clipOf(content), clipOf(run)]).toEqual(
      Array.from({ length: 3 }, () => ({
        left: 100,
        top: 202,
        right: 180,
        bottom: 238,
      })),
    );
    expect(reads.count).toBe(1);
  });

  test("a nested cell shows no more than the cell holding it", () => {
    const outer = paintCell({ box: CELL, clip: UPRIGHT });
    const inner = paintCell({
      box: { left: 90, top: 210, width: 60, height: 100 },
      holder: outer.content,
      clip: { band: { top: 0, bottom: 100 }, content: "upright" },
    });

    expect(createPaintedClipReader()(inner.run)).toEqual({
      left: 100,
      top: 210,
      right: 150,
      bottom: 238,
    });
  });

  test.each([
    {
      name: "beside",
      box: { left: 200, top: 210, width: 60, height: 20 },
      edge: { left: 180, top: 210, right: 180, bottom: 230 },
    },
    {
      name: "below",
      box: { left: 110, top: 300, width: 60, height: 20 },
      edge: { left: 110, top: 238, right: 170, bottom: 238 },
    },
  ])(
    "a nested cell $name what its holder shows ends at the holder's edge",
    ({ box, edge }) => {
      const outer = paintCell({ box: CELL, clip: UPRIGHT });
      const inner = paintCell({
        box,
        holder: outer.content,
        clip: { band: { top: 0, bottom: 20 }, content: "upright" },
      });
      const clip = createPaintedClipReader()(inner.run);

      expect(clip).toEqual(edge);
      const text = new DOMRect(box.left, box.top, box.width, box.height);
      expect(shownPart(text, clip)).toBeUndefined();
      expect(
        clipCaret({ left: box.left, top: box.top, height: 10 }, clip),
      ).toEqual({ type: "hidden", left: edge.left, top: edge.top });
    },
  );

  test.each([1, 1.5])(
    "a cell with a fractional height keeps its band at zoom %p",
    (zoom) => {
      const page = document.createElement("div");
      page.className = "layout-page";
      page.getBoundingClientRect = () =>
        new DOMRect(0, 0, 800 * zoom, 1000 * zoom);
      Object.defineProperty(page, "offsetHeight", { value: 1000 });
      const { run, content } = paintCell({
        box: { left: 100, top: 200, width: 80, height: 40 },
        holder: page,
        clip: UPRIGHT,
      });
      const cell = content.parentElement;
      if (!cell) throw new TypeError("The cell is not painted.");
      // The browser rounds the cell's own height, not its box.
      cell.getBoundingClientRect = () =>
        new DOMRect(100, 200, 80 * zoom, 40.25 * zoom);

      expect(createPaintedClipReader()(run)).toEqual({
        left: 100,
        top: 200 + 2 * zoom,
        right: 100 + 80 * zoom,
        bottom: 200 + 38 * zoom,
      });
    },
  );

  test("a cell nested in turned text is bounded by the turned cell", () => {
    const outer = paintCell({
      box: CELL,
      clip: { ...UPRIGHT, content: "turned" },
    });
    const inner = paintCell({
      box: { left: 110, top: 205, width: 10, height: 30 },
      holder: outer.content,
      clip: { band: { top: 0, bottom: 4 }, content: "upright" },
    });

    expect(createPaintedClipReader()(inner.run)).toEqual({
      left: 100,
      top: 202,
      right: 180,
      bottom: 238,
    });
  });
});

const CLIP = { left: 10, top: 20, right: 50, bottom: 60 };

describe("what a clip leaves", () => {
  test.each([
    { name: "inside", caret: { left: 20, top: 30, height: 10 }, shown: 10 },
    { name: "cut below", caret: { left: 20, top: 55, height: 10 }, shown: 5 },
    { name: "cut above", caret: { left: 20, top: 15, height: 10 }, shown: 5 },
    {
      name: "at the side",
      caret: { left: 50, top: 30, height: 10 },
      shown: 10,
    },
  ])("a caret $name shows its part", ({ caret, shown }) => {
    expect(clipCaret(caret, CLIP)).toMatchObject({
      type: "shown",
      height: shown,
    });
  });

  test.each([
    {
      name: "below",
      caret: { left: 20, top: 70 },
      edge: { left: 20, top: 60 },
    },
    { name: "above", caret: { left: 20, top: 0 }, edge: { left: 20, top: 20 } },
    {
      name: "past the side",
      caret: { left: 90, top: 30 },
      edge: { left: 50, top: 30 },
    },
  ])("a caret $name is hidden at the nearest edge", ({ caret, edge }) => {
    expect(clipCaret({ ...caret, height: 10 }, CLIP)).toEqual({
      type: "hidden",
      ...edge,
    });
  });

  test("a box outside leaves nothing, one across the edge its inner part", () => {
    expect(
      shownPart({ left: 20, top: 60, right: 30, bottom: 70 }, CLIP),
    ).toBeUndefined();
    expect(
      shownPart({ left: 0, top: 50, right: 30, bottom: 70 }, CLIP),
    ).toEqual({ left: 10, top: 50, right: 30, bottom: 60 });
  });
});

describe("resolvePaintedCaret", () => {
  const caretIn = (run: HTMLElement, top: number): PaintedCaret => ({
    element: run,
    left: 120,
    top,
    height: 10,
  });

  test("a line one page cuts off is found where the next page shows it", () => {
    const cut = paintCell({ box: CELL, clip: UPRIGHT });
    const next = paintCell({
      box: { ...CELL, top: 1200 },
      clip: UPRIGHT,
    });

    expect(
      resolvePaintedCaret([
        () => [caretIn(cut.run, 260), caretIn(next.run, 1210)],
      ]),
    ).toMatchObject({ type: "shown", element: next.run, top: 1210 });
  });

  test("a hidden line is not looked for another way", () => {
    const cut = paintCell({ box: CELL, clip: UPRIGHT });
    const elsewhere = paintCell({ box: CELL });

    expect(
      resolvePaintedCaret([
        () => [caretIn(cut.run, 260)],
        () => [caretIn(elsewhere.run, 210)],
      ]),
    ).toMatchObject({ type: "hidden", element: cut.run, top: 238 });
  });
});

type PageOptions = {
  top: number;
  scale?: number;
  run: Box;
  span: [number, number];
};

/** One page's copy of a split row: a paragraph `[1, 20)` with one empty run. */
const paintCopy = ({ top, scale = 1, run: runBox, span }: PageOptions) => {
  const page = document.createElement("div");
  page.className = "layout-page";
  const body = document.createElement("div");
  body.className = "layout-page-content";
  page.append(body);
  const { content, run } = paintCell({
    box: {
      ...CELL,
      top,
      width: CELL.width * scale,
      height: CELL.height * scale,
    },
    holder: body,
    clip: UPRIGHT,
    scale,
  });
  const paragraph = document.createElement("div");
  paragraph.className = "layout-paragraph";
  paragraph.dataset["pmStart"] = "1";
  paragraph.dataset["pmEnd"] = "20";
  const line = document.createElement("div");
  line.className = "layout-line";
  Object.defineProperty(line, "offsetHeight", { value: 20 });
  content.append(paragraph);
  paragraph.append(line);
  line.append(run);
  run.dataset["pmStart"] = String(span[0]);
  run.dataset["pmEnd"] = String(span[1]);
  placed(run, runBox);
  page.getBoundingClientRect = () => new DOMRect(0, 0, 400, 1000 * scale);
  Object.defineProperty(page, "offsetHeight", { value: 1000 });
  return { page, run };
};

const ORIGIN = () => new DOMRect(0, 0, 0, 0);

describe("a split row's two copies", () => {
  const RUN = { left: 110, width: 30, height: 10 };

  test("a position without text is found beside the copy that shows", () => {
    const pages = document.createElement("div");
    const cut = paintCopy({
      top: 200,
      run: { ...RUN, top: 300 },
      span: [2, 6],
    });
    const shown = paintCopy({
      top: 1200,
      run: { ...RUN, top: 1210 },
      span: [2, 6],
    });
    pages.append(cut.page, shown.page);

    expect(getCaretPositionFromDom(pages, 9, ORIGIN())).toMatchObject({
      type: "shown",
      caret: { y: 1210 },
    });
  });

  test("scrolling goes to the copy that shows", () => {
    const { root, pages, tops } = scrollRoot();
    pages.append(
      paintCopy({ top: 200, run: { ...RUN, top: 300 }, span: [5, 9] }).page,
      paintCopy({ top: 1200, run: { ...RUN, top: 1210 }, span: [5, 9] }).page,
    );

    scrollPagesToPmPosition(pages, 5);
    root.remove();

    expect(tops).toEqual([1165]);
  });
});

test.each([
  { name: "a line break", run: { width: 0, height: 10 }, collapsed: false },
  { name: "collapsed spaces", run: { width: 0, height: 0 }, collapsed: true },
])("scrolling to $name goes to the copy that shows", ({ run, collapsed }) => {
  const { root, pages, tops } = scrollRoot();
  for (const { top, lineTop } of [
    { top: 200, lineTop: 300 },
    { top: 1200, lineTop: 1210 },
  ]) {
    const copy = paintCopy({
      top,
      run: { ...run, left: 110, top: lineTop },
      span: [5, 9],
    });
    if (collapsed) {
      copy.run.dataset["collapsedTrailingSpaces"] = "true";
      const word = document.createElement("span");
      placed(word, { left: 80, top: lineTop, width: 30, height: 10 });
      copy.run.before(word);
    }
    pages.append(copy.page);
  }

  scrollPagesToPmPosition(pages, 5);
  root.remove();

  // The first copy's cell ends at 238, which would centre at 188.
  expect(tops).toEqual([1210 + run.height / 2 - 50]);
});

test("scrolling passes over a word that starts at its cell's side", () => {
  const { root, pages, tops } = scrollRoot();
  const word = { width: 30, height: 10 };
  pages.append(
    paintCopy({
      top: 200,
      run: { ...word, left: CELL.left + CELL.width, top: 210 },
      span: [5, 9],
    }).page,
    paintCopy({
      top: 1200,
      run: { ...word, left: 110, top: 1210 },
      span: [5, 9],
    }).page,
  );

  scrollPagesToPmPosition(pages, 5);
  root.remove();

  expect(tops).toEqual([1165]);
});

test("a line hidden above its cell stays hidden when zoomed out", () => {
  const pages = document.createElement("div");
  // 20 px at half size is 10 px on screen, ending 2 px above what shows.
  const { page } = paintCopy({
    top: 200,
    scale: 0.5,
    run: { left: 110, top: 189, width: 0, height: 0 },
    span: [5, 9],
  });
  pages.append(page);

  expect(getCaretPositionFromDom(pages, 5, ORIGIN())).toMatchObject({
    type: "hidden",
    y: 201,
  });
});

const scrollRoot = () => {
  const root = document.createElement("div");
  root.dataset["folioScroll"] = "";
  const pages = document.createElement("div");
  placed(root, { left: 0, top: 0, width: 400, height: 100 });
  Object.defineProperty(root, "clientHeight", { value: 100 });
  const tops: (number | undefined)[] = [];
  Object.defineProperty(root, "scrollTo", {
    value: (options: ScrollToOptions) => tops.push(options.top),
  });
  root.append(pages);
  document.body.append(root);
  return { root, pages, tops };
};

describe("what still needs a hidden line's place", () => {
  test("scrolling to a cut-off line goes to the edge of its cell", () => {
    const { root, pages, tops } = scrollRoot();
    const page = document.createElement("div");
    page.className = "layout-page-content";
    const { content, run } = paintCell({
      box: CELL,
      holder: page,
      clip: UPRIGHT,
    });
    content.classList.add("layout-paragraph");
    run.dataset["pmStart"] = "5";
    run.dataset["pmEnd"] = "9";
    placed(run, { left: 110, top: 700, width: 30, height: 10 });
    pages.append(page);

    scrollPagesToPmPosition(pages, 5);
    root.remove();

    // The cell shows down to 238, which the view centres.
    expect(tops).toEqual([188]);
  });

  test("a card whose anchor is cut off stays at the edge of its cell", () => {
    const item = { id: "comment-1", anchorPos: 5 };
    const resolved = resolveSidebarItemPositions({
      items: [item],
      anchorPositions: new Map(),
      renderedDomContext: {
        getCoordinatesForPosition: () => ({ type: "hidden", x: 10, y: 38 }),
        findElementsForRange: () => [],
        getRectsForRange: () => [],
        getContainerOffset: () => ({ x: 0, y: 20 }),
      },
      zoom: 1,
      cardHeights: new Map(),
      lastKnown: new Map(),
    });

    expect(resolved).toEqual([{ item, y: 58 }]);
  });
});
