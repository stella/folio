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
  /** Lays the document out. Not called once the wait was settled or cancelled. */
  layout: (stage: FirstPaintStage) => void;
  /** Another pass laid the document out instead. */
  onSettled?: () => void;
};

export type OpeningLayout = {
  /** Start waiting. Returns the cancellation, for a document replaced or closed. */
  open: (opening: Opening) => () => void;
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
  // The wait of the prepared state and the wait of its view can overlap.
  const pending = new Set<PendingOpening>();
  return {
    open({ documentIdentity, fonts, preview, layout, onSettled }) {
      let cancelPreview: (() => void) | null = null;
      const entry: PendingOpening = {
        documentIdentity,
        end: () => {
          pending.delete(entry);
          cancelPreview?.();
          cancelPreview = null;
        },
        complete: (stage) => {
          if (!pending.has(entry)) return;
          entry.end();
          layout(stage);
        },
        settled: () => {
          entry.end();
          onSettled?.();
        },
      };
      pending.add(entry);
      const start = () => {
        if (!pending.has(entry)) return;
        const cancel = preview(entry.complete);
        if (cancel === null) entry.complete("firstPaint");
        else if (pending.has(entry)) cancelPreview = cancel;
        else cancel();
      };
      void fonts.then(start, start);
      return entry.end;
    },
    isPending: () => pending.size > 0,
    waitsFor: (documentIdentity) =>
      [...pending].some((entry) => entry.documentIdentity === documentIdentity),
    finish: () => {
      for (const entry of [...pending]) entry.complete("firstPaint");
    },
    settle: () => {
      for (const entry of [...pending]) entry.settled();
    },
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
