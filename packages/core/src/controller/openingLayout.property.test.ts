/**
 * However the font wait, the preview, a forced layout and a replacement
 * interleave, an opening lays its document out at most once, and never after
 * another pass did or after it was cancelled. However openings follow one
 * another, the open document is laid out and no other.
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
          opening.open({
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
                opening.close("opened");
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

  test("at rest the pages show the open document", async () => {
    // The commands are what the editors do: a view made, or an input changed,
    // begins the wait again, and a replaced document closes its own first.
    const command = fc.oneof(
      fc.record({
        type: fc.constantFrom("open", "replace"),
        hasPreview: fc.boolean(),
      }),
      fc.record({ type: fc.constantFrom("finish", "layoutAsked", "close") }),
      fc.record({
        type: fc.constantFrom("fontsLoaded", "previewShown"),
        wait: fc.nat({ max: 11 }),
      }),
    );
    await assertProperty(
      fc.asyncProperty(
        fc.array(command, { maxLength: 12 }),
        async (commands) => {
          const opening = createOpeningLayout();
          const waits: { loadFonts: () => void; showPages: () => void }[] = [];
          const laidOut: number[] = [];
          let current: number | null = null;
          let loads = 0;
          const layOut = (load: number) => {
            expect(load).toBe(current ?? -1);
            laidOut.push(load);
            opening.settle();
          };
          const open = (load: number, hasPreview: boolean) => {
            const fonts = Promise.withResolvers<void>();
            const wait = { loadFonts: fonts.resolve, showPages: () => {} };
            waits.push(wait);
            opening.open({
              documentIdentity: String(load),
              fonts: fonts.promise,
              preview: (finish) => {
                if (!hasPreview) return null;
                wait.showPages = () => finish("previewPainted");
                return () => {};
              },
              layout: () => layOut(load),
            });
            expect(opening.waitsFor(String(load))).toBe(true);
          };
          const drain = async () => {
            await Promise.resolve();
            await Promise.resolve();
          };
          for (const step of commands) {
            switch (step.type) {
              case "replace":
                opening.close(String(current));
                loads += 1;
                current = loads;
                open(current, step.hasPreview);
                break;
              case "open":
                if (current !== null) open(current, step.hasPreview);
                break;
              case "close":
                opening.close(String(current));
                current = null;
                break;
              case "finish":
                opening.finish();
                break;
              case "layoutAsked":
                if (current !== null) layOut(current);
                break;
              case "fontsLoaded":
                waits.at(step.wait)?.loadFonts();
                break;
              case "previewShown":
                waits.at(step.wait)?.showPages();
                break;
              default:
                step satisfies never;
            }
            await drain();
          }
          for (const wait of waits) wait.loadFonts();
          await drain();
          for (const wait of waits) wait.showPages();
          await drain();
          expect(opening.isPending()).toBe(false);
          if (current !== null) expect(laidOut.at(-1)).toBe(current);
        },
      ),
      { id: "at rest the open document is laid out" },
    );
  });
});
