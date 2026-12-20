import { expect, type Page } from "@playwright/test";

export type Box = { left: number; top: number; right: number; bottom: number };

export type Line = { text: string; pageIndex?: number };

/** What each adapter draws over the pages, by selector. */
export type DrawnSelectors = {
  caret: string;
  selection: string;
  layers?: Readonly<Record<string, string>>;
};

export type Drawn = {
  line: Box;
  /** The bottom of the first table row. */
  rowBottom: number | null;
  carets: Box[];
  highlights: Box[];
  layers: Record<string, Box[]>;
  /** Where the browser's own caret stands: drawing moves it to ours. */
  nativeCaretTop: number | null;
};

/**
 * One step reads everything. A redraw replaces carets and highlights, so one
 * found in one step and measured in the next measures as an empty box, and a
 * count says nothing about which selection was drawn.
 */
export const readDrawn = (
  page: Page,
  selectors: DrawnSelectors,
  { text, pageIndex = 0 }: Line,
): Promise<Drawn | null> =>
  page.evaluate(
    ({ caret, selection, layers, wanted, index }) => {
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
      if (!run) return null;
      const row = document.querySelector(".layout-table-row");
      const native = document.getSelection();
      const range =
        native && native.rangeCount > 0 ? native.getRangeAt(0) : null;
      return {
        line: boxOf(run),
        rowBottom: row ? boxOf(row).bottom : null,
        carets: boxesOf(caret),
        highlights: boxesOf(selection),
        layers: Object.fromEntries(
          Object.entries(layers).map(([name, selector]) => [
            name,
            boxesOf(selector),
          ]),
        ),
        nativeCaretTop:
          range && range.getClientRects().length > 0 ? boxOf(range).top : null,
      };
    },
    {
      caret: selectors.caret,
      selection: selectors.selection,
      layers: selectors.layers ?? {},
      wanted: text,
      index: pageIndex,
    },
  );

export type DrawnWhenOptions = {
  line: Line;
  what: string;
  holds: (drawn: Drawn) => boolean;
};

/** Waits for a picture that can only follow the new selection; returns it. */
export const drawnWhen = async (
  page: Page,
  selectors: DrawnSelectors,
  { line, what, holds }: DrawnWhenOptions,
): Promise<Drawn> => {
  const last: { drawn?: Drawn } = {};
  await expect
    .poll(async () => {
      const drawn = await readDrawn(page, selectors, line);
      if (!drawn || !holds(drawn)) return drawn;
      last.drawn = drawn;
      return what;
    })
    .toBe(what);
  if (!last.drawn) throw new TypeError(`Nothing was read for ${what}.`);
  return last.drawn;
};
