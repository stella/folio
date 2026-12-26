import { expect, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { createPaginator } from "./paginator";
import type { FlowRegion, PageState } from "./paginator";
import type { PageMargins, ParagraphFragment } from "./types";

const WIDTH = 400;
const HEIGHT = 300;

const marginsArb = fc.record<PageMargins>({
  top: fc.integer({ min: 0, max: 120 }),
  right: fc.constant(20),
  bottom: fc.integer({ min: 0, max: 120 }),
  left: fc.constant(20),
});

const perSectionArb = fc.array(fc.option(marginsArb, { nil: undefined }), {
  maxLength: 3,
});

const notesByPageArb = fc
  .array(
    fc.tuple(fc.integer({ min: 1, max: 6 }), fc.integer({ min: 0, max: 60 })),
    {
      maxLength: 4,
    },
  )
  .map((entries) => new Map(entries));

const columnsArb = fc.record({
  count: fc.integer({ min: 1, max: 3 }),
  gap: fc.constant(10),
});

const stepArb = fc.oneof(
  fc.record({
    type: fc.constant("text"),
    height: fc.integer({ min: 1, max: 80 }),
  }),
  fc.record({
    type: fc.constant("note"),
    height: fc.integer({ min: 1, max: 40 }),
  }),
  fc.record({ type: fc.constant("advance") }),
  fc.record({ type: fc.constant("page") }),
  fc.record({ type: fc.constant("nextPage") }),
  fc.record({ type: fc.constant("columns"), columns: columnsArb }),
  fc.record({
    type: fc.constant("continuation"),
    height: fc.integer({ min: 0, max: 30 }),
    spaceAfter: fc.integer({ min: 0, max: 10 }),
  }),
  fc.record({
    type: fc.constant("section"),
    margins: marginsArb,
    pageHeight: fc.integer({ min: HEIGHT, max: HEIGHT + 100 }),
    applyImmediately: fc.boolean(),
    restartsAt: fc.option(fc.integer({ min: 1, max: 4 }), { nil: undefined }),
    placement: fc.constantFrom("continuous", "nextPage"),
  }),
);

const fragmentOf = (id: number): ParagraphFragment => ({
  kind: "paragraph",
  blockId: `p${id}`,
  x: 0,
  y: 0,
  width: 100,
  height: 1,
  fromLine: 0,
  toLine: 1,
});

/** The region a page state offers the flow at its cursor. */
const regionAt = (state: PageState): FlowRegion => ({
  height: state.contentBottom - state.cursorY,
  trailingSpacing: state.trailingSpacing,
  footnoteHeight: state.footnoteHeight,
  footnoteHeightFloor: state.footnoteHeightFloor,
  footnoteDemandHeight: state.footnoteDemandHeight,
  footnoteIds: state.page.footnoteIds ?? [],
});

test(
  "the next flow region is priced as the region the flow then finds",
  async () => {
    await assertProperty(
      fc.property(
        fc.record({
          margins: marginsArb,
          firstPageMargins: fc.option(marginsArb, { nil: undefined }),
          sectionFirstPageMargins: perSectionArb,
          sectionEvenPageMargins: perSectionArb,
          footnoteReservedHeights: notesByPageArb,
          footnoteCarriedHeights: notesByPageArb,
          columns: columnsArb,
          steps: fc.array(stepArb, { minLength: 1, maxLength: 16 }),
        }),
        ({ steps, firstPageMargins, ...options }) => {
          const paginator = createPaginator({
            ...options,
            ...(firstPageMargins ? { firstPageMargins } : {}),
            pageSize: { w: WIDTH, h: HEIGHT },
          });
          const advance = () => {
            const predicted = paginator.getNextFlowRegion();
            expect(regionAt(paginator.forceColumnBreak())).toEqual(predicted);
          };
          let sectionIndex = 0;
          for (const [index, step] of steps.entries()) {
            switch (step.type) {
              case "text":
                paginator.addFragment(fragmentOf(index), step.height);
                break;
              case "note":
                paginator.addFootnoteHeight(step.height, [index]);
                break;
              case "advance":
                advance();
                break;
              case "nextPage": {
                const predicted = paginator.getNextPageRegion();
                if (predicted === undefined) break;
                expect(regionAt(paginator.advanceToNextPage())).toEqual(
                  predicted,
                );
                break;
              }
              case "page":
                paginator.forcePageBreak();
                break;
              case "columns":
                paginator.updateColumns(step.columns);
                break;
              case "continuation":
                paginator.setPageTopContinuation({
                  height: step.height,
                  spaceAfter: step.spaceAfter,
                  place: () => {
                    paginator.addUnflowedFragment(fragmentOf(index));
                  },
                });
                break;
              case "section":
                sectionIndex += 1;
                paginator.updatePageLayout(
                  { w: WIDTH, h: step.pageHeight },
                  step.margins,
                  step.applyImmediately,
                );
                paginator.startSection({
                  sectionIndex,
                  placement: step.placement,
                  ...(step.restartsAt === undefined
                    ? {}
                    : {
                        pageNumbering: {
                          type: "restart",
                          start: step.restartsAt,
                        },
                      }),
                });
                break;
              default:
                step satisfies never;
            }
          }
          advance();
        },
      ),
      { id: "core.layout.next-flow-region", numRuns: 300 },
    );
  },
  propertyTestTimeout(15_000),
);
