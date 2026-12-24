import { describe, expect, setDefaultTimeout, test } from "bun:test";
import fc from "fast-check";

import {
  propertyConfig,
  propertyTestTimeout,
} from "../../../../test/property-testing";
import {
  createDocumentChangeNotifier,
  DOCUMENT_CHANGE_NOTIFY_DELAY_MS,
  DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS,
} from "./documentChangeNotification";

setDefaultTimeout(propertyTestTimeout(30_000));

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

/** Makes edits `gaps` apart, lets them settle, and tells when each was reported. */
const typeWithGaps = (gaps: readonly number[]) => {
  let now = 0;
  let nextId = 1;
  let timersArmed = 0;
  const timers = new Map<number, { due: number; callback: () => void }>();
  const notifier = createDocumentChangeNotifier({
    setTimer: (callback, delayMs) => {
      const id = nextId++;
      timersArmed += 1;
      timers.set(id, { due: now + delayMs, callback });
      return id;
    },
    clearTimer: (id) => {
      timers.delete(id);
    },
  });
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

  const edits: number[] = [];
  const reports: Report[] = [];
  let unreported: number[] = [];
  const report = () => {
    reports.push({ at: now, edits: unreported });
    unreported = [];
  };
  for (const gap of gaps) {
    advanceTo(now + gap);
    edits.push(now);
    unreported.push(now);
    notifier.schedule(report);
  }
  advanceTo(now + DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS);
  return { edits, reports, timersArmed, timersLeft: timers.size };
};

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

  test("every edit is reported once, no later than the longest wait and no sooner than the edits settle", () => {
    fc.assert(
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
});
