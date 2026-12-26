import {
  afterAll,
  beforeAll,
  describe,
  expect,
  jest,
  setDefaultTimeout,
  test,
} from "bun:test";
import * as fc from "fast-check";

import { acquireHarnessDom } from "../../../../test/harnessDom";
import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import { CANONICAL_COMPOSITION_FLUSH_DELAY_MS } from "./canonicalInputTimer";
import {
  createDocumentChangeNotifiers,
  DOCUMENT_CHANGE_NOTIFY_DELAY_MS,
  DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS,
} from "./documentChangeNotification";

let releaseDom: () => void = () => undefined;
beforeAll(() => {
  releaseDom = acquireHarnessDom();
});
afterAll(() => releaseDom());
setDefaultTimeout(propertyTestTimeout(30_000));

/** A mounted view, as far as a composition shows on it. */
const createView = () => ({
  composing: false,
  dom: document.createElement("div"),
});

/** Mostly typing on, sometimes a pause long enough to settle. */
const gapMs = fc.oneof(
  {
    weight: 40,
    arbitrary: fc.integer({ min: 0, max: DOCUMENT_CHANGE_NOTIFY_DELAY_MS - 1 }),
  },
  {
    weight: 1,
    arbitrary: fc.integer({
      min: DOCUMENT_CHANGE_NOTIFY_DELAY_MS,
      max: 2 * DOCUMENT_CHANGE_NOTIFY_DELAY_MS,
    }),
  },
);

type Report = { at: number; edits: readonly number[] };

/** A clock the test moves, with the timers armed on it. */
const createTestClock = () => {
  let now = 0;
  let nextId = 1;
  let timersArmed = 0;
  const timers = new Map<number, { due: number; callback: () => void }>();
  const clock = {
    setTimer: (callback: () => void, delayMs: number) => {
      const id = nextId++;
      timersArmed += 1;
      timers.set(id, { due: now + delayMs, callback });
      return id;
    },
    clearTimer: (id: number) => {
      timers.delete(id);
    },
  };
  const advanceTo = (end: number) => {
    for (;;) {
      const [id, timer] =
        [...timers]
          .filter(([, { due }]) => due <= end)
          .toSorted(([, a], [, b]) => a.due - b.due)
          .at(0) ?? [];
      if (id === undefined || timer === undefined) break;
      now = timer.due;
      timers.delete(id);
      timer.callback();
    }
    now = end;
  };
  return {
    clock,
    advanceTo,
    now: () => now,
    timersArmed: () => timersArmed,
    timersLeft: () => timers.size,
  };
};

/** Makes edits `gaps` apart, lets them settle, and tells when each was reported. */
const typeWithGaps = (gaps: readonly number[]) => {
  const { clock, advanceTo, now, timersArmed, timersLeft } = createTestClock();
  const notifier = createDocumentChangeNotifiers({
    clock,
    composingViews: () => null,
  }).create();

  const edits: number[] = [];
  const reports: Report[] = [];
  let unreported: number[] = [];
  const report = () => {
    reports.push({ at: now(), edits: unreported });
    unreported = [];
  };
  for (const gap of gaps) {
    advanceTo(now() + gap);
    edits.push(now());
    unreported.push(now());
    notifier.schedule(report);
  }
  advanceTo(now() + DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
  return {
    edits,
    reports,
    timersArmed: timersArmed(),
    timersLeft: timersLeft(),
  };
};

type Step =
  | { type: "edit"; story: 0 | 1 }
  | { type: "wait"; ms: number }
  | { type: "startComposition" }
  /** Not every browser says when a composition ends. */
  | { type: "endComposition"; isAnnounced: boolean }
  | { type: "openNextDocument" };

const step: fc.Arbitrary<Step> = fc.oneof(
  {
    weight: 4,
    arbitrary: fc.record({
      type: fc.constant("edit" as const),
      story: fc.constantFrom(0 as const, 1 as const),
    }),
  },
  { weight: 4, arbitrary: gapMs.map((ms) => ({ type: "wait" as const, ms })) },
  fc.constant({ type: "startComposition" as const }),
  fc.boolean().map((isAnnounced) => ({
    type: "endComposition" as const,
    isAnnounced,
  })),
  fc.constant({ type: "openNextDocument" as const }),
);

describe("document change notifier", () => {
  test("typing every 100 ms is reported every longest wait, and once more when it stops", () => {
    const { edits, reports, timersArmed } = typeWithGaps(
      Array.from({ length: 61 }, () => 100),
    );
    // Each longest wait starts at the first edit after the report before it.
    expect(reports.map(({ at }) => at)).toEqual([
      1_100, 2_100, 3_100, 4_100, 5_100, 6_100, 6_350,
    ]);
    expect(reports.flatMap((report) => report.edits)).toEqual(edits);
    // A key arms one timer; only the first of a wait arms a second.
    expect(timersArmed).toBe(edits.length + reports.length);
  });

  test("every edit is reported once, no later than the longest wait and no sooner than the edits settle", async () => {
    await fc.assert(
      fc.property(fc.array(gapMs, { minLength: 1, maxLength: 80 }), (gaps) => {
        const { edits, reports, timersLeft } = typeWithGaps(gaps);
        expect(reports.flatMap((report) => report.edits)).toEqual(edits);
        expect(timersLeft).toBe(0);
        for (const report of reports) {
          const waited = report.at - (report.edits.at(0) ?? Number.NaN);
          const quiet = report.at - (report.edits.at(-1) ?? Number.NaN);
          expect(waited).toBeLessThanOrEqual(
            DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS,
          );
          expect(
            quiet === DOCUMENT_CHANGE_NOTIFY_DELAY_MS ||
              waited === DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS,
          ).toBe(true);
        }
      }),
      propertyConfig(),
    );
  });

  test("the view that composes says when it ends, whichever views are mounted", () => {
    jest.useFakeTimers();
    try {
      const { clock, advanceTo } = createTestClock();
      const body = createView();
      let isComposing = true;
      let asked = 0;
      const reports: string[] = [];
      const notifier = createDocumentChangeNotifiers({
        clock,
        composingViews: () => {
          if (!isComposing) return null;
          asked += 1;
          return [createView(), null, body];
        },
      }).create();
      body.composing = true;
      notifier.schedule(() => reports.push("edit"));
      advanceTo(DOCUMENT_CHANGE_NOTIFY_DELAY_MS);
      jest.advanceTimersByTime(DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
      expect(asked).toBe(1);
      expect(reports).toEqual([]);

      body.composing = false;
      isComposing = false;
      body.dom.dispatchEvent(new Event("compositionend"));
      jest.advanceTimersByTime(CANONICAL_COMPOSITION_FLUSH_DELAY_MS);
      expect(reports).toEqual(["edit"]);
    } finally {
      jest.useRealTimers();
    }
  });

  test("a report never comes during a composition, nor for a document that has left", async () => {
    jest.useFakeTimers();
    try {
      await fc.assert(
        fc.property(fc.array(step, { maxLength: 60 }), (steps) => {
          const { clock, advanceTo, now, timersLeft } = createTestClock();
          const view = createView();
          let isComposing = false;
          let shown = 0;
          const unreported = [new Set<number>(), new Set<number>()] as const;
          const notifiers = createDocumentChangeNotifiers({
            clock,
            composingViews: () => (isComposing ? [view] : null),
          });
          const stories = [notifiers.create(), notifiers.create()] as const;
          const endComposition = (isAnnounced: boolean) => {
            isComposing = false;
            view.composing = false;
            if (isAnnounced) {
              view.dom.dispatchEvent(new Event("compositionend"));
              jest.advanceTimersByTime(CANONICAL_COMPOSITION_FLUSH_DELAY_MS);
            }
          };
          const edit = (story: 0 | 1) => {
            const editedDocument = shown;
            unreported[story].add(now());
            stories[story].schedule(() => {
              expect(isComposing).toBe(false);
              expect(editedDocument).toBe(shown);
              unreported[story].clear();
            });
          };

          for (const taken of steps) {
            switch (taken.type) {
              case "edit":
                edit(taken.story);
                break;
              case "wait":
                advanceTo(now() + taken.ms);
                break;
              case "startComposition":
                isComposing = true;
                view.composing = true;
                break;
              case "endComposition":
                endComposition(taken.isAnnounced);
                break;
              case "openNextDocument":
                notifiers.cancelAll();
                shown += 1;
                for (const edits of unreported) edits.clear();
                expect(stories.some(({ isPending }) => isPending())).toBe(
                  false,
                );
                expect(timersLeft()).toBe(0);
                break;
              default:
                taken satisfies never;
            }
          }
          // The next edit reports whatever an unannounced end left waiting.
          endComposition(false);
          edit(0);
          edit(1);
          advanceTo(now() + DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
          expect(unreported.map(({ size }) => size)).toEqual([0, 0]);
          expect(timersLeft()).toBe(0);
        }),
        propertyConfig(),
      );
    } finally {
      jest.useRealTimers();
    }
  });
});
