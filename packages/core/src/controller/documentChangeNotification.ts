import { panic } from "better-result";
import type { EditorView } from "prosemirror-view";

import { afterCanonicalCompositionSettles } from "./canonicalInputTimer";
import type { SchedulerClock } from "./layoutScheduler";

/**
 * How long a host waits after the last edit before it builds the document for
 * its change notification. Edits closer together than this share one build.
 */
export const DOCUMENT_CHANGE_NOTIFY_DELAY_MS = 250;

// Counted from the first edit still waiting. Each notification copies the
// document for the host, so this stays well above the delay; and hosts save
// some seconds after the last one, so it stays below that and a typist who
// never pauses does not make them save after every one.
/** The longest wait while edits keep coming. */
export const DOCUMENT_CHANGE_NOTIFY_MAX_WAIT_MS = 1_000;

export type DocumentChangeNotifier = {
  /** Calls the last `notify` once edits settle or the longest wait ends. */
  schedule: (notify: () => void) => void;
  flush: () => void;
  cancel: () => void;
  isPending: () => boolean;
};

type DocumentChangeNotifiersOptions = {
  clock: Pick<SchedulerClock, "setTimer" | "clearTimer">;
  /** The mounted views while one composes, else null. */
  composingViews: () =>
    readonly (Pick<EditorView, "composing" | "dom"> | null)[] | null;
};

/** Calls a host where nothing else would take what it throws. */
export const callHost = (
  call: () => void,
  onError: (error: Error) => void,
): void => {
  try {
    call();
  } catch (error) {
    try {
      onError(error instanceof Error ? error : new Error(String(error)));
    } catch (thrown) {
      globalThis.reportError(thrown);
    }
  }
};

// One owner for every notifier of a document, one per story or kind of change.
// `cancelAll` is for the moment the document leaves the editor: a notification
// does not say which document it is about, so later it would pass for one of
// the next. The document cannot be read during a composition, so each of them
// waits for its end.
/** Owns when the host hears of edits. */
export const createDocumentChangeNotifiers = ({
  clock,
  composingViews,
}: DocumentChangeNotifiersOptions): {
  create: () => DocumentChangeNotifier;
  cancelAll: () => void;
  /** Cancels every notification; whether one was pending. */
  takePending: () => boolean;
  /** Commits an open composition at once, as leaving its view does. */
  finishComposition: () => void;
} => {
  const notifiers: DocumentChangeNotifier[] = [];

  /** Calls `resume` after the open composition; null when none is open. */
  const afterComposition = (resume: () => void) => {
    const views = composingViews();
    if (!views) return null;
    // Only the composing view says when it ends. Between that and the settled
    // document no view composes, and any of them will do.
    const view =
      views.find((mounted) => mounted?.composing) ??
      views.find((mounted) => mounted !== null) ??
      panic("A composition requires an editor view.");
    return afterCanonicalCompositionSettles(view, resume);
  };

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

  const cancelAll = () => {
    for (const notifier of notifiers) notifier.cancel();
  };

  return {
    create,
    cancelAll,
    takePending: () => {
      const isPending = notifiers.some((notifier) => notifier.isPending());
      cancelAll();
      return isPending;
    },
    finishComposition: () => {
      for (const view of composingViews() ?? [])
        view?.dom.dispatchEvent(new FocusEvent("blur"));
    },
  };
};
