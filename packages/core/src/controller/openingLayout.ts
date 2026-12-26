/**
 * The time between a document being opened and its pages being painted.
 *
 * The first layout waits for the document's fonts and may follow a preview of
 * page 1. The editor view can exist before that, made by a key, a click or an
 * API call, while the page container is empty or still shows the document that
 * was replaced. This owns the wait, so there are two ways out of it and both
 * leave the pages showing the opened document:
 *
 * - `finish()`: what needs the pages (a caret move by line, a hit test, a
 *   scroll to a position) runs the waiting layout now.
 * - `settle()`: a complete layout someone else ran ends the wait, so no later
 *   pass replaces pages that were already read. A face that loads afterwards
 *   relays out through `watchLayoutFontLoads`, only if it changes a width.
 *
 * There is one wait, for the open document. Only the next `open()` takes it
 * over, and only `close()`, for a document replaced or closed, drops it with
 * nothing in its place: a caller cannot leave an open document unpainted by
 * cancelling the wait it began itself.
 *
 * @packageDocumentation
 * @internal
 */
import { isNavigationKey } from "../prosemirror/nativeSelection";
import type { FirstPaintStage } from "./afterFirstPaint";

type Opening = {
  /**
   * Which document opens. Not its content: another document can hold the same
   * content on other pages.
   */
  documentIdentity: string;
  /** Settles once the fonts the first layout measures have loaded. */
  fonts: Promise<unknown>;
  /**
   * Shows page 1 ahead of the layout and returns its cancellation, or `null`
   * to lay out at once.
   */
  preview: (finish: (stage: FirstPaintStage) => void) => (() => void) | null;
  /**
   * Lays the document out from its state by then: its view may have been made
   * or destroyed meanwhile. Not called once the wait ended another way.
   */
  layout: (stage: FirstPaintStage) => void;
  /** Another pass laid the document out instead. */
  onSettled?: () => void;
};

export type OpeningLayout = {
  /** Start waiting, in place of the wait there is. */
  open: (opening: Opening) => void;
  /** The document was replaced or closed: nothing of it is laid out any more. */
  close: (documentIdentity: string) => void;
  isPending: () => boolean;
  /** Whether the first layout of this document is still to come. */
  waitsFor: (documentIdentity: string) => boolean;
  /** Run the waiting layout now. Does nothing when none is waiting. */
  finish: () => void;
  /** A complete layout of the opened document was committed. */
  settle: () => void;
};

type PendingOpening = {
  documentIdentity: string;
  end: () => void;
  complete: (stage: FirstPaintStage) => void;
  settled: () => void;
};

export const createOpeningLayout = (): OpeningLayout => {
  let pending: PendingOpening | null = null;
  return {
    open({ documentIdentity, fonts, preview, layout, onSettled }) {
      let cancelPreview: (() => void) | null = null;
      const entry: PendingOpening = {
        documentIdentity,
        end: () => {
          if (pending === entry) pending = null;
          cancelPreview?.();
          cancelPreview = null;
        },
        complete: (stage) => {
          if (pending !== entry) return;
          entry.end();
          layout(stage);
        },
        settled: () => {
          entry.end();
          onSettled?.();
        },
      };
      pending?.end();
      pending = entry;
      const start = () => {
        if (pending !== entry) return;
        const cancel = preview(entry.complete);
        if (cancel === null) entry.complete("firstPaint");
        else if (pending === entry) cancelPreview = cancel;
        else cancel();
      };
      void fonts.then(start, start);
    },
    close: (documentIdentity) => {
      if (pending?.documentIdentity === documentIdentity) pending.end();
    },
    isPending: () => pending !== null,
    waitsFor: (documentIdentity) =>
      pending?.documentIdentity === documentIdentity,
    finish: () => pending?.complete("firstPaint"),
    settle: () => pending?.settled(),
  };
};

const PAGE_INPUT_EVENTS = [
  "pointerdown",
  "mousedown",
  "contextmenu",
  "drop",
] as const;

/**
 * Run `finish` before input that reads the pages reaches a handler: a press, a
 * context menu, a drop or a navigation key. A press on a page this replaces is
 * then hit-tested against the new one; the element under it is gone, so no
 * handler reads a position from it. Typing and pointer moves do not wait for
 * the pages, and leave the opening alone.
 */
export const finishBeforePageInput = (
  target: HTMLElement,
  finish: () => void,
): (() => void) => {
  const onPointer = () => finish();
  const onKeyDown = (event: KeyboardEvent) => {
    if (isNavigationKey(event)) finish();
  };
  for (const type of PAGE_INPUT_EVENTS)
    target.addEventListener(type, onPointer, true);
  target.addEventListener("keydown", onKeyDown, true);
  return () => {
    for (const type of PAGE_INPUT_EVENTS)
      target.removeEventListener(type, onPointer, true);
    target.removeEventListener("keydown", onKeyDown, true);
  };
};
