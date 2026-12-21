import { describe, expect, test } from "bun:test";

import { LAYOUT_MEASURE, type LayoutRunOptions } from "./layoutRunOptions";
import { createLayoutScheduler, type SchedulerClock } from "./layoutScheduler";

type TestState = { id: number };

const makeFakeClock = () => {
  let time = 0;
  let nextId = 1;
  const tasks: Array<() => void> = [];
  const timers = new Map<number, () => void>();
  const frames = new Map<number, () => void>();

  const clock: SchedulerClock = {
    now: () => time,
    queueMicrotask: (callback) => {
      tasks.push(callback);
    },
    setTimer: (cb) => {
      const id = nextId++;
      timers.set(id, cb);
      return id;
    },
    clearTimer: (id) => {
      timers.delete(id);
    },
    requestFrame: (cb) => {
      const id = nextId++;
      frames.set(id, cb);
      return id;
    },
    cancelFrame: (id) => {
      frames.delete(id);
    },
  };

  const fireAll = (map: Map<number, () => void>): void => {
    const callbacks = [...map.values()];
    map.clear();
    for (const run of callbacks) {
      run();
    }
  };

  return {
    clock,
    advance: (ms: number) => {
      time += ms;
    },
    fireTasks: () => {
      for (const task of tasks.splice(0)) task();
    },
    fireTimers: () => fireAll(timers),
    fireFrames: () => fireAll(frames),
    pendingTimers: () => timers.size,
    pendingFrames: () => frames.size,
  };
};

type SchedulerRigOptions = {
  leadingFrame?: boolean;
  onReadState?: (state: TestState | null) => void;
};

/** A scheduler over a mutable "view" state, recording every run. */
const makeRig = ({
  leadingFrame = false,
  onReadState,
}: SchedulerRigOptions = {}) => {
  const fake = makeFakeClock();
  const view: { state: TestState | null } = { state: { id: 0 } };
  const runs: { state: TestState; options: LayoutRunOptions }[] = [];
  const scheduler = createLayoutScheduler({
    readState: () => {
      onReadState?.(view.state);
      return view.state;
    },
    runLayout: (state, options) => {
      runs.push({ state, options });
    },
    debounceMs: 32,
    leadingFrame,
    maxDelayMs: 96,
    clock: fake.clock,
  });
  const edit = (id: number, paint?: () => (() => void) | undefined): void => {
    view.state = { id };
    scheduler.schedule(paint);
  };
  return {
    fake,
    view,
    runs,
    scheduler,
    edit,
    ids: () => runs.map((run) => run.state.id),
  };
};

describe("layoutScheduler", () => {
  test("coalesces a burst into one layout run of the state current at the frame", () => {
    const rig = makeRig();

    rig.edit(1);
    rig.edit(2);
    rig.edit(3);

    // One armed debounce timer, nothing run yet.
    expect(rig.fake.pendingTimers()).toBe(1);
    expect(rig.runs).toHaveLength(0);

    rig.fake.fireTimers(); // debounce elapses -> schedules a frame
    rig.fake.fireFrames(); // frame runs layout once

    expect(rig.ids()).toEqual([3]);
  });

  test("runs an incremental transaction pass", () => {
    const rig = makeRig();

    rig.edit(1);
    rig.fake.fireTimers();
    rig.fake.fireFrames();

    expect(rig.runs.map((run) => run.options)).toEqual([
      { reason: "transaction", measure: LAYOUT_MEASURE.incremental },
    ]);
  });

  // #1142: an edit schedules a pass, the host replaces the state wholesale
  // (ref.loadDocument), and the frame only comes afterwards (a hidden page).
  test("lays out the state that replaced the edited one, never the edited one", () => {
    const rig = makeRig({ leadingFrame: true });

    rig.edit(1);
    rig.view.state = { id: 2 };
    rig.fake.advance(16_000);
    rig.fake.fireTimers();
    rig.fake.fireFrames();

    expect(rig.ids()).toEqual([2]);
  });

  test("skips the pass when there is no editor state", () => {
    const rig = makeRig({ leadingFrame: true });

    rig.edit(1);
    rig.view.state = null;
    rig.fake.fireFrames();

    expect(rig.runs).toHaveLength(0);
  });

  test("fast passes coalesce edits in one turn and yield within the same frame", () => {
    const rig = makeRig({ leadingFrame: true });
    rig.edit(1);
    rig.fake.fireFrames();
    rig.fake.advance(5);
    rig.edit(2);
    rig.edit(3);
    expect(rig.fake.pendingTimers()).toBe(0);
    expect(rig.ids()).toEqual([1]);
    rig.fake.fireTasks();
    expect(rig.ids()).toEqual([1, 3]);
    rig.fake.advance(20);
    rig.edit(4);
    rig.fake.fireTasks();
    expect(rig.ids()).toEqual([1, 3]);
    rig.fake.fireFrames();
    expect(rig.ids()).toEqual([1, 3, 4]);
  });

  test.each(["flush", "dispose"] as const)(
    "a stale task after %s cannot consume the next request",
    (action) => {
      const rig = makeRig({ leadingFrame: true });
      rig.edit(1);
      rig.fake.fireFrames();
      rig.fake.advance(20);
      rig.edit(2);
      rig.scheduler[action]();
      rig.fake.advance(100);
      rig.edit(3);
      rig.fake.fireTasks();
      expect(rig.ids()).toEqual(action === "flush" ? [1, 2] : [1]);
      rig.fake.fireFrames();
      expect(rig.ids().at(-1)).toBe(3);
    },
  );

  test("expensive passes retain the debounce until a cheap pass completes", () => {
    const rig = makeRig({
      leadingFrame: true,
      onReadState: (state) => {
        if (state?.id === 1) rig.fake.advance(45);
      },
    });
    rig.edit(1);
    rig.fake.fireFrames();
    rig.edit(2);
    rig.edit(3);
    rig.fake.fireTasks();
    expect(rig.fake.pendingTimers()).toBe(1);
    rig.fake.fireTimers();
    rig.fake.fireFrames();
    rig.fake.advance(20);
    rig.edit(4);
    rig.fake.fireTasks();
    expect(rig.ids()).toEqual([1, 3, 4]);
  });

  test("disposal releases the frame guard after a fast pass", () => {
    const rig = makeRig({ leadingFrame: true });
    rig.edit(1);
    rig.fake.fireFrames();
    rig.fake.advance(5);
    rig.edit(2);
    rig.fake.fireTasks();
    expect(rig.ids()).toEqual([1, 2]);
    expect(rig.fake.pendingFrames()).toBe(1);
    rig.scheduler.dispose();
    expect(rig.fake.pendingFrames()).toBe(0);
  });

  test("a frame-only clock paints the first edit immediately and debounces the rest", () => {
    const rig = makeRig({ leadingFrame: true });

    delete rig.fake.clock.queueMicrotask;
    rig.edit(1);
    rig.edit(2);

    expect(rig.fake.pendingTimers()).toBe(0);
    expect(rig.fake.pendingFrames()).toBe(1);
    expect(rig.runs).toHaveLength(0);

    rig.fake.fireFrames();

    expect(rig.ids()).toEqual([2]);

    rig.edit(3);
    rig.edit(4);

    expect(rig.fake.pendingTimers()).toBe(1);
    expect(rig.fake.pendingFrames()).toBe(0);

    rig.fake.fireTimers();
    rig.fake.fireFrames();

    expect(rig.ids()).toEqual([2, 4]);
  });

  test("exceeding maxDelay flushes with zero debounce", () => {
    const rig = makeRig();

    rig.edit(1);
    rig.fake.advance(100); // past maxDelay since the first edit
    rig.edit(2); // re-arms with delay 0
    rig.fake.fireTimers();
    rig.fake.fireFrames();

    expect(rig.ids()).toEqual([2]);
  });

  test.each([false, true])(
    "flush runs a pending pass at once and only once (leading frame: %p)",
    (leadingFrame) => {
      const { fake, runs, scheduler, view } = makeRig({ leadingFrame });
      let cleared = 0;
      scheduler.schedule(() => () => {
        cleared += 1;
      });
      view.state = { id: 1 };
      scheduler.flush();
      expect(runs.map(({ state }) => state.id)).toEqual([1]);
      expect(cleared).toBe(leadingFrame ? 1 : 0);
      fake.fireTimers();
      fake.fireFrames();
      scheduler.flush();
      expect(runs).toHaveLength(1);
    },
  );

  test("flush does nothing without a pending pass or after dispose", () => {
    const { fake, runs, scheduler } = makeRig();
    scheduler.flush();
    scheduler.schedule();
    scheduler.dispose();
    scheduler.flush();
    fake.fireTimers();
    fake.fireFrames();
    expect(runs).toEqual([]);
  });

  test("flush from inside a pass leaves an edit made there to its own pass", () => {
    const fake = makeFakeClock();
    let depth = 0;
    let runs = 0;
    const scheduler = createLayoutScheduler({
      readState: () => ({ id: runs }),
      runLayout: () => {
        depth += 1;
        expect(depth).toBe(1);
        runs += 1;
        if (runs === 1) {
          scheduler.schedule();
          scheduler.flush();
        }
        depth -= 1;
      },
      debounceMs: 32,
      maxDelayMs: 96,
      clock: fake.clock,
    });
    scheduler.schedule();
    scheduler.flush();
    expect(runs).toBe(1);
    fake.fireTimers();
    fake.fireFrames();
    expect(runs).toBe(2);
  });

  test("dispose cancels a pending run", () => {
    const rig = makeRig();

    rig.edit(1);
    rig.scheduler.dispose();
    rig.fake.fireTimers();
    rig.fake.fireFrames();

    expect(rig.runs).toHaveLength(0);
    expect(rig.fake.pendingTimers()).toBe(0);
    expect(rig.fake.pendingFrames()).toBe(0);
  });

  test("dispose cancels a pending leading frame", () => {
    const rig = makeRig({ leadingFrame: true });

    rig.edit(1);
    rig.scheduler.dispose();
    rig.fake.fireFrames();

    expect(rig.runs).toHaveLength(0);
    expect(rig.fake.pendingFrames()).toBe(0);
  });

  test("clears the leading paint before reading the latest state", () => {
    const events: string[] = [];
    const rig = makeRig({
      leadingFrame: true,
      onReadState: () => {
        events.push("read");
      },
    });
    rig.edit(1, () => () => {
      events.push("clear");
    });
    rig.fake.fireFrames();
    expect(events).toEqual([]);
    rig.view.state = { id: 2 };
    rig.fake.fireFrames();
    expect(events).toEqual(["clear", "read"]);
    expect(rig.ids()).toEqual([2]);
  });

  test.each([0, 1])(
    "a new edit or disposal clears the paint once after %i frames",
    (frames) => {
      for (const action of ["edit", "dispose"]) {
        const rig = makeRig({ leadingFrame: true });
        let cleared = 0;
        rig.edit(1, () => () => {
          cleared += 1;
        });
        if (frames) rig.fake.fireFrames();
        if (action === "edit") rig.edit(2);
        else rig.scheduler.dispose();
        expect(cleared).toBe(action === "dispose" ? 1 : 0);
        rig.fake.fireFrames();
        expect(rig.ids()).toEqual(action === "edit" ? [2] : []);
        expect(cleared).toBe(1);
        expect(rig.fake.pendingFrames()).toBe(0);
      }
    },
  );

  test("only the leading edit after each idle interval paints early", () => {
    const rig = makeRig({ leadingFrame: true });
    const paints: number[] = [];
    const clears: number[] = [];
    const edit = (id: number) => {
      rig.edit(id, () => {
        paints.push(id);
        return () => {
          clears.push(id);
        };
      });
    };
    for (const id of [1, 3, 5]) {
      edit(id);
      rig.fake.fireFrames();
      rig.fake.fireFrames();
      edit(id + 1);
      rig.fake.fireTimers();
      rig.fake.fireFrames();
      rig.fake.advance(96);
    }
    expect(paints).toEqual([1, 3, 5]);
    expect(clears).toEqual(paints);
    expect(rig.ids()).toEqual([1, 2, 3, 4, 5, 6]);
  });

  test("a declined paint keeps the first frame and a burst skips previews", () => {
    const rig = makeRig({ leadingFrame: true });
    let attempts = 0;
    const decline = () => {
      attempts += 1;
      return undefined;
    };
    rig.edit(1, decline);
    rig.fake.fireFrames();
    expect(rig.ids()).toEqual([1]);
    rig.edit(2, decline);
    rig.fake.fireTimers();
    rig.fake.fireFrames();
    expect(rig.ids()).toEqual([1, 2]);
    expect(attempts).toBe(1);
  });
});
