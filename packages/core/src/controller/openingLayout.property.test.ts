/**
 * However the font wait, the preview, a forced layout and a replacement
 * interleave, an opening lays its document out at most once, and never after
 * another pass did or after it was cancelled.
 */

import { describe, expect, setDefaultTimeout, test } from "bun:test";
import * as fc from "fast-check";

import {
  assertProperty,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import type { FirstPaintStage } from "./afterFirstPaint";
import { createOpeningLayout } from "./openingLayout";

setDefaultTimeout(propertyTestTimeout(30_000));

const EVENTS = [
  "fontsLoaded",
  "fontsFailed",
  "previewShown",
  "finish",
  "settle",
  "cancel",
] as const;

describe("opening layout", () => {
  test("an opening ends once, by its layout, another pass or its cancellation", async () => {
    await assertProperty(
      fc.property(
        fc.array(fc.constantFrom(...EVENTS), { maxLength: 12 }),
        fc.boolean(),
        async (events, hasPreview) => {
          const opening = createOpeningLayout();
          const fonts = Promise.withResolvers<void>();
          const ends: ("layout" | "settled" | "cancelled")[] = [];
          const shown: { finish?: (stage: FirstPaintStage) => void } = {};
          let previewShowing = false;
          const cancel = opening.open({
            documentIdentity: "opened",
            fonts: fonts.promise,
            preview: (finish) => {
              expect(ends).toEqual([]);
              if (!hasPreview) return null;
              shown.finish = finish;
              previewShowing = true;
              return () => {
                previewShowing = false;
              };
            },
            layout: () => {
              ends.push("layout");
              // The pass this starts reports itself, as in the editors.
              opening.settle();
            },
            onSettled: () => ends.push("settled"),
          });
          for (const event of events) {
            const pending = opening.isPending();
            switch (event) {
              case "fontsLoaded":
                fonts.resolve();
                break;
              case "fontsFailed":
                fonts.reject(new DOMException("A face failed", "NetworkError"));
                break;
              case "previewShown":
                shown.finish?.("previewPainted");
                break;
              case "finish":
                opening.finish();
                expect(opening.isPending()).toBe(false);
                break;
              case "settle":
                opening.settle();
                expect(opening.isPending()).toBe(false);
                break;
              case "cancel":
                cancel();
                if (pending) ends.push("cancelled");
                break;
              default:
                event satisfies never;
            }
            await Promise.resolve();
            await Promise.resolve();
            expect(ends).toHaveLength(opening.isPending() ? 0 : 1);
            expect(opening.waitsFor("opened")).toBe(opening.isPending());
            expect(opening.waitsFor("replaced")).toBe(false);
            if (!opening.isPending()) expect(previewShowing).toBe(false);
          }
          fonts.resolve();
        },
      ),
      { id: "an opening ends once" },
    );
  });
});
