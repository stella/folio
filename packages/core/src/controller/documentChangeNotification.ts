import type { SchedulerClock } from "./layoutScheduler";

/**
 * How long a host waits after the last edit before it builds the document for
 * its change notification. Edits closer together than this share one build.
 */
export const DOCUMENT_CHANGE_NOTIFY_DELAY_MS = 250;

// Each notification copies the document for the host, so this stays well above
// the delay; and hosts save some seconds after the last one, so it stays below
// that and a typist who never pauses does not make them save after every one.
/** The longest wait while edits keep coming, counted from the first of them. */
export const DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS = 1_000;

export type DocumentChangeNotifier = {
  /** Notify once edits settle or the longest wait ends. The last `notify` counts. */
  schedule: (notify: () => void) => void;
  /** Send the pending notification now. */
  flush: () => void;
  cancel: () => void;
  isPending: () => boolean;
};

type DocumentChangeNotifiersOptions = {
  clock: Pick<SchedulerClock, "setTimer" | "clearTimer">;
  /** Call `resume` after an open composition; null when none is open. */
  afterComposition: (resume: () => void) => (() => void) | null;
};

// One owner for every notifier of a document, one per story or kind of change.
// `cancelAll` is for the moment the document leaves the editor: a notification
// does not say which document it is about, so later it would pass for one of
// the next. The document cannot be read during a composition, so each of them
// waits for its end.
/** Owns when the host hears of edits to the document an editor shows. */
export const createDocumentChangeNotifiers = ({
  clock,
  afterComposition,
}: DocumentChangeNotifiersOptions): {
  create: () => DocumentChangeNotifier;
  cancelAll: () => void;
} => {
  const notifiers: DocumentChangeNotifier[] = [];

  const create = (): DocumentChangeNotifier => {
    let pending: (() => void) | null = null;
    let timers: { settle: number; longest: number } | null = null;
    let stopWaiting: (() => void) | null = null;

    const clearTimers = () => {
      if (!timers) return;
      clock.clearTimer(timers.settle);
      clock.clearTimer(timers.longest);
      timers = null;
    };
    const cancel = () => {
      clearTimers();
      stopWaiting?.();
      stopWaiting = null;
      pending = null;
    };
    const flush = () => {
      if (!pending) return;
      clearTimers();
      // Asked anew each time: not every composition announces its end.
      stopWaiting?.();
      stopWaiting = afterComposition(() => {
        stopWaiting = null;
        flush();
      });
      if (stopWaiting) return;
      const notify = pending;
      cancel();
      notify();
    };

    const notifier: DocumentChangeNotifier = {
      schedule: (notify) => {
        pending = notify;
        if (timers) clock.clearTimer(timers.settle);
        timers = {
          settle: clock.setTimer(flush, DOCUMENT_CHANGE_NOTIFY_DELAY_MS),
          longest:
            timers?.longest ??
            clock.setTimer(flush, DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS),
        };
      },
      flush,
      cancel,
      isPending: () => pending !== null,
    };
    notifiers.push(notifier);
    return notifier;
  };

  return {
    create,
    cancelAll: () => {
      for (const notifier of notifiers) notifier.cancel();
    },
  };
};
