import { describe, expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  type NotedLayout,
  reflowFootnoteColumns,
} from "./footnoteColumnReflow";
import type { Fragment, Layout, Page } from "./types";

const LINE = 16;
const BODY = 224;
const SEPARATOR = 10;
const COLUMN_WIDTH = 100;

/** Lines that stay together, and the height of the notes they refer to. */
type Group = { lines: number; notes: number; startsPage: boolean };

const groupArb: fc.Arbitrary<Group> = fc.record({
  lines: fc.integer({ min: 1, max: 7 }),
  notes: fc.oneof(fc.constant(0), fc.integer({ min: 8, max: 100 })),
  startsPage: fc.integer({ min: 0, max: 9 }).map((roll) => roll === 0),
});

const pageOf = (number: number, columns: 1 | 2): Page => ({
  number,
  logicalNumber: number,
  fragments: [],
  margins: { top: 0, right: 0, bottom: 0, left: 0 },
  size: { w: columns * COLUMN_WIDTH, h: BODY },
  ...(columns === 2 ? { columns: { count: 2, gap: 0 } } : {}),
});

/**
 * Fill pages with the groups as the engine does: a note takes its room when
 * the line that refers to it is placed, which may be a column too late.
 */
const fillPages = (
  groups: readonly Group[],
  columns: 1 | 2,
  floors: ReadonlyMap<number, number>,
): NotedLayout => {
  const pages: Page[] = [];
  const noteDemands = new Map<number, number>();
  let column = 0;
  let y = 0;
  const openPage = (): Page => {
    const page = pageOf(pages.length + 1, columns);
    const floor = floors.get(page.number) ?? 0;
    if (floor > 0) page.footnoteReservedHeight = floor;
    pages.push(page);
    column = 0;
    y = 0;
    return page;
  };
  const reservedWith = ({ number }: Page, notes: number): number => {
    const demand = noteDemands.get(number) ?? 0;
    const added = notes === 0 ? 0 : notes + (demand === 0 ? SEPARATOR : 0);
    return Math.max(floors.get(number) ?? 0, demand + added);
  };
  let page = openPage();
  for (const [index, { lines, notes, startsPage }] of groups.entries()) {
    if (startsPage && page.fragments.length > 0) page = openPage();
    const height = lines * LINE;
    while (
      page.fragments.length > 0 &&
      y + height > BODY - reservedWith(page, notes)
    ) {
      if (column + 1 < columns) {
        column += 1;
        y = 0;
      } else {
        page = openPage();
      }
    }
    if (notes > 0) {
      const demand = noteDemands.get(page.number) ?? 0;
      noteDemands.set(
        page.number,
        demand + notes + (demand === 0 ? SEPARATOR : 0),
      );
      page.footnoteReservedHeight = Math.max(
        floors.get(page.number) ?? 0,
        noteDemands.get(page.number) ?? 0,
      );
      page.footnoteIds = [...(page.footnoteIds ?? []), index];
    }
    page.fragments.push({
      kind: "paragraph",
      blockId: String(index),
      fromLine: 0,
      toLine: lines,
      x: column * COLUMN_WIDTH,
      y,
      width: COLUMN_WIDTH,
      height,
    });
    y += height;
  }
  return {
    layout: { pageSize: { w: columns * COLUMN_WIDTH, h: BODY }, pages },
    noteDemands,
  };
};

const lowestText = ({ fragments }: Page): number =>
  Math.max(
    0,
    ...fragments.map((fragment: Fragment) =>
      "height" in fragment ? fragment.y + fragment.height : 0,
    ),
  );

const pagesWithTextInNotes = ({ pages }: Layout): number[] =>
  pages
    .filter(
      (page) => lowestText(page) > BODY - (page.footnoteReservedHeight ?? 0),
    )
    .map(({ number }) => number);

const placedGroups = ({ pages }: Layout): string[] =>
  pages.flatMap(({ fragments }) =>
    fragments.map(({ blockId }) => String(blockId)),
  );

describe("notes under text in columns", () => {
  test(
    "have their room and never meet the text, in a bounded number of layouts",
    async () => {
      await assertProperty(
        fc.property(
          fc.array(groupArb, { minLength: 1, maxLength: 60 }),
          (groups) => {
            let layouts = 0;
            const result = reflowFootnoteColumns({
              initial: fillPages(groups, 2, new Map()),
              runLayout: (floors) => {
                layouts += 1;
                return fillPages(groups, 2, floors);
              },
            });
            expect(pagesWithTextInNotes(result)).toEqual([]);
            for (const page of result.pages) {
              const ids = page.footnoteIds ?? [];
              const own = ids.reduce(
                (sum, id) => sum + (groups[id]?.notes ?? 0),
                ids.length > 0 ? SEPARATOR : 0,
              );
              expect(page.footnoteReservedHeight ?? 0).toBe(own);
            }
            // At most a page, a fragment and a note each, and a few after that.
            expect(layouts).toBeLessThanOrEqual(4 * groups.length + 1);
            expect(placedGroups(result)).toEqual(
              groups.map((_group, index) => String(index)),
            );
          },
        ),
        { id: "footnotes.column-reflow-settles", numRuns: 1000 },
      );
    },
    propertyTestTimeout(60_000),
  );

  test(
    "take no other layout where the text stands in one column",
    async () => {
      await assertProperty(
        fc.property(
          fc.array(groupArb, { minLength: 1, maxLength: 60 }),
          (groups) => {
            const initial = fillPages(groups, 1, new Map());
            let layouts = 0;
            const result = reflowFootnoteColumns({
              initial,
              runLayout: (floors) => {
                layouts += 1;
                return fillPages(groups, 1, floors);
              },
            });
            expect(layouts).toBe(0);
            expect(result).toBe(initial.layout);
          },
        ),
        { id: "footnotes.column-reflow-one-column", numRuns: 200 },
      );
    },
    propertyTestTimeout(20_000),
  );

  test("get equal room on every page when settling takes too long", () => {
    // Larger notes with every layout, until both pages reserve alike.
    let layouts = 0;
    const layoutWith = (floors: ReadonlyMap<number, number>): NotedLayout => {
      const alike = floors.has(1) && floors.get(1) === floors.get(2);
      const demand = 20 + layouts;
      const pages = [1, 2].map((number): Page => {
        const reserved = Math.max(demand, floors.get(number) ?? 0);
        const page = pageOf(number, 2);
        page.footnoteIds = [number];
        page.footnoteReservedHeight = reserved;
        page.fragments.push({
          kind: "paragraph",
          blockId: String(number),
          fromLine: 0,
          toLine: 1,
          x: 0,
          y: BODY - reserved - (alike ? LINE : 0),
          width: COLUMN_WIDTH,
          height: LINE,
        });
        return page;
      });
      return {
        layout: { pageSize: { w: 2 * COLUMN_WIDTH, h: BODY }, pages },
        noteDemands: new Map([
          [1, demand],
          [2, demand + (alike ? 0 : 1)],
        ]),
      };
    };
    const result = reflowFootnoteColumns({
      initial: layoutWith(new Map()),
      runLayout: (floors) => {
        layouts += 1;
        return layoutWith(floors);
      },
    });
    // Two pages of one fragment and one note each: seven layouts to settle in.
    expect(layouts).toBe(8);
    expect(pagesWithTextInNotes(result)).toEqual([]);
  });
});
