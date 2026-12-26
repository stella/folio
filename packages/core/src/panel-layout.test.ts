import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../test/property-testing";
import {
  COMMENTS_TRACK_WIDTH,
  type CommentsPresentation,
  computePanelLayout,
  outlinePanelRequest,
  type OutlinePresentation,
  overlayAfterLayout,
  PANEL_METRICS,
  type PanelLayoutInput,
  requestedOutline,
} from "./panel-layout";

setDefaultTimeout(propertyTestTimeout(5_000));

const input = fc.record({
  availableWidth: fc.integer({ min: 0, max: 4000 }),
  pageWidth: fc.integer({ min: 100, max: 2400 }),
  outline: fc.constantFrom("absent", "available"),
  comments: fc.constantFrom("closed", "open"),
}) satisfies fc.Arbitrary<PanelLayoutInput>;

/** Presentations from least to most room taken beside the page. */
const OUTLINE_RANK = {
  none: 0,
  drawer: 1,
  rail: 2,
  column: 3,
  expanded: 4,
} as const satisfies Record<OutlinePresentation, number>;
const COMMENTS_RANK = {
  hidden: 0,
  drawer: 1,
  column: 2,
} as const satisfies Record<CommentsPresentation, number>;

describe("computePanelLayout", () => {
  test("an explicitly opened outline reserves a track and leaves room for the document", () => {
    for (const availableWidth of [320, 390, 480, 800, 1300]) {
      const layout = computePanelLayout({
        availableWidth,
        pageWidth: 816,
        outline: "expanded",
        comments: "closed",
      });
      expect(layout.outline).toBe("expanded");
      expect(layout.outlineTrackWidth).toBeLessThanOrEqual(
        PANEL_METRICS.outlineColumnWidth,
      );
      expect(layout.outlineTrackWidth).toBeGreaterThanOrEqual(
        PANEL_METRICS.controlMinimumSize,
      );
      expect(layout.outlineTrackWidth).toBeLessThanOrEqual(
        Math.max(
          PANEL_METRICS.controlMinimumSize,
          (availableWidth - layout.commentsGutter) / 2,
        ),
      );
    }
  });

  test("an explicitly opened outline keeps comments in a drawer until both columns fit", () => {
    const layout = computePanelLayout({
      availableWidth: 1300,
      pageWidth: 816,
      outline: "expanded",
      comments: "open",
    });
    expect(layout.comments).toBe("drawer");
    expect(layout.commentsGutter).toBe(0);
    expect(layout.outlineTrackWidth).toBe(PANEL_METRICS.outlineColumnWidth);

    const columnsFit = computePanelLayout({
      availableWidth: 1500,
      pageWidth: 816,
      outline: "expanded",
      comments: "open",
    });
    expect(columnsFit.comments).toBe("column");
    const totalTrackWidth =
      columnsFit.outlineTrackWidth +
      816 +
      2 * PANEL_METRICS.pageMargin +
      columnsFit.commentsGutter;
    expect(totalTrackWidth).toBeLessThanOrEqual(1500);
  });

  test("the tracks it hands out always fit beside the page", async () => {
    await fc.assert(
      fc.property(input, (layoutInput) => {
        const layout = computePanelLayout(layoutInput);
        const taken =
          layout.outlineTrackWidth +
          layoutInput.pageWidth +
          2 * PANEL_METRICS.pageMargin +
          layout.commentsGutter;
        const anyTrack =
          layout.outlineTrackWidth > 0 || layout.commentsGutter > 0;
        expect(!anyTrack || taken <= layoutInput.availableWidth).toBe(true);
        expect(layout.commentsGutter).toBe(
          layout.comments === "column" ? COMMENTS_TRACK_WIDTH : 0,
        );
      }),
      propertyConfig(),
    );
  });

  test("a panel the user did not ask for takes no room", async () => {
    await fc.assert(
      fc.property(input, (layoutInput) => {
        const layout = computePanelLayout(layoutInput);
        expect(layout.outline === "none").toBe(
          layoutInput.outline === "absent",
        );
        expect(layout.comments === "hidden").toBe(
          layoutInput.comments === "closed",
        );
      }),
      propertyConfig(),
    );
  });

  test("more width never demotes a panel", async () => {
    const monotonicLayout = fc.property(
      input,
      fc.integer({ min: 0, max: 2000 }),
      (layoutInput, extra) => {
        const narrower = computePanelLayout(layoutInput);
        const wider = computePanelLayout({
          ...layoutInput,
          availableWidth: layoutInput.availableWidth + extra,
        });
        expect(OUTLINE_RANK[wider.outline]).toBeGreaterThanOrEqual(
          OUTLINE_RANK[narrower.outline],
        );
        expect(COMMENTS_RANK[wider.comments]).toBeGreaterThanOrEqual(
          COMMENTS_RANK[narrower.comments],
        );
      },
    );
    await fc.assert(
      monotonicLayout,
      propertyConfig({
        seed: -448549325,
        path: "66:5:0:0:0:0:1:0:6:1:3:4:4:4:4:3",
      }),
    );
    await fc.assert(monotonicLayout, propertyConfig());
  });

  test("the tier names the presentation", async () => {
    await fc.assert(
      fc.property(input, (layoutInput) => {
        const layout = computePanelLayout(layoutInput);
        const hasDrawer =
          layout.outline === "drawer" ||
          layout.outline === "expanded" ||
          layout.comments === "drawer";
        if (hasDrawer) {
          expect(layout.tier).toBe("narrow");
        } else if (layout.outline === "rail") {
          expect(layout.tier).toBe("medium");
        } else {
          expect(layout.tier).toBe("wide");
        }
        // At a tier's threshold, the tier fits.
        const atWide = computePanelLayout({
          ...layoutInput,
          availableWidth: layout.thresholds.wide,
        });
        expect(atWide.tier).toBe("wide");
      }),
      propertyConfig(),
    );
  });
});

describe("an opened outline", () => {
  test("takes its own track at every width, and closes once a column fits it", () => {
    for (const availableWidth of [480, 800, 1100, 1500, 2400]) {
      const layout = computePanelLayout({
        availableWidth,
        pageWidth: 816,
        outline: requestedOutline("outline", "available"),
        comments: "open",
      });
      expect(layout.outline).toBe("expanded");
      expect(layout.outlineTrackWidth).toBeGreaterThanOrEqual(
        PANEL_METRICS.controlMinimumSize,
      );
      expect(overlayAfterLayout("outline", layout)).toBe("outline");
    }
    expect(requestedOutline("outline", "absent")).toBe("absent");
    expect(requestedOutline("comments", "available")).toBe("available");
    expect(
      overlayAfterLayout("outline", { outline: "column", comments: "hidden" }),
    ).toBe("none");
    expect(
      overlayAfterLayout("outline", { outline: "none", comments: "hidden" }),
    ).toBe("none");
    expect(
      overlayAfterLayout("comments", { outline: "rail", comments: "column" }),
    ).toBe("none");
    expect(
      overlayAfterLayout("comments", { outline: "rail", comments: "drawer" }),
    ).toBe("comments");
  });
});

test("host-pinned outlines keep a readable track without opening a drawer", () => {
  expect(outlinePanelRequest(true, 1)).toBe("absent");
  expect(outlinePanelRequest(true, 2)).toBe("available");
  expect(outlinePanelRequest(false, 2, "pinned")).toBe("absent");
  expect(outlinePanelRequest(true, 0, "pinned")).toBe("absent");
  for (const availableWidth of [375, 920, 1800]) {
    const outline = outlinePanelRequest(true, 1, "pinned");
    const layout = computePanelLayout({
      availableWidth,
      pageWidth: 816,
      comments: "open",
      outline: requestedOutline("outline", outline),
    });
    expect(layout.outline).toBe("column");
    expect(layout.outlineTrackWidth).toBe(
      Math.min(availableWidth / 2, PANEL_METRICS.outlineColumnWidth),
    );
    expect(overlayAfterLayout("outline", layout)).toBe("none");
    expect(layout.comments).toBe(
      availableWidth >= layout.thresholds.wide ? "column" : "drawer",
    );
  }
});
