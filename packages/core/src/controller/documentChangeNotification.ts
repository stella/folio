import type { SchedulerClock } from "./layoutScheduler";

/**
 * How long a host waits after the last edit before it builds the document for
 * its change notification. Edits closer together than this share one build.
 */
export const DOCUMENT_CHANGE_NOTIFY_DELAY_MS = 250;

/**
 * The longest a notification waits while edits keep coming closer together
 * than that, counted from the first of them. Each one copies the document for
 * the host, so it stays well above the delay; and hosts save some seconds after
 * the last notification, so it stays below that and a typist who never pauses
 * does not make them save after every one.
 */
export const DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS = 1_000;

export type DocumentChangeNotifier = {
  /**
   * Notify once the edits settle, or when the longest wait of the first one
   * still waiting is over. A repeated call replaces `notify`.
   */
  schedule: (notify: () => void) => void;
  /** Drop the pending notification, for one sent now or no longer wanted. */
  cancel: () => void;
  isPending: () => boolean;
};

/** Owns when the host hears of edits to one story of the document. */
export const createDocumentChangeNotifier = (
  clock: Pick<SchedulerClock, "setTimer" | "clearTimer">,
): DocumentChangeNotifier => {
  let pending: {
    notify: () => void;
    settleTimer: number;
    longestTimer: number;
  } | null = null;

  const cancel = () => {
    if (!pending) return;
    clock.clearTimer(pending.settleTimer);
    clock.clearTimer(pending.longestTimer);
    pending = null;
  };

  const run = () => {
    const notify = pending?.notify;
    cancel();
    notify?.();
  };

  return {
    schedule: (notify) => {
      if (pending) clock.clearTimer(pending.settleTimer);
      pending = {
        notify,
        settleTimer: clock.setTimer(run, DOCUMENT_CHANGE_NOTIFY_DELAY_MS),
        longestTimer:
          pending?.longestTimer ??
          clock.setTimer(run, DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS),
      };
    },
    cancel,
    isPending: () => pending !== null,
  };
};
