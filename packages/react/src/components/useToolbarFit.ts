import {
  type FocusEvent,
  type RefObject,
  useLayoutEffect,
  useRef,
  useState,
} from "react";

import { fitToolbar, TOOLBAR_GAP_PX } from "./toolbarFit";

/** Marks a tool in the bar with its id, so its width can be read. */
export const TOOLBAR_TOOL_ATTRIBUTE = "data-folio-tool";

export type ToolbarRankEntry =
  { type: "tool"; id: string; section: string } | { type: "label" };

/** A width is read in whole pixels, so half a pixel may be missing from it. */
const ROUNDING_PX = 0.5;

const widthOf = (element: HTMLElement | null): number =>
  element === null || element.offsetWidth === 0
    ? 0
    : element.offsetWidth + ROUNDING_PX;

const toolElement = (bar: HTMLElement, id: string): Element | null =>
  bar.querySelector(`:scope > [${TOOLBAR_TOOL_ATTRIBUTE}="${CSS.escape(id)}"]`);

type ToolbarFitRefs = {
  bar: RefObject<HTMLDivElement | null>;
  /** Control that always stands at the end of the bar. */
  pinned: RefObject<HTMLDivElement | null>;
  /** Words of that control, which it always draws and clips without room. */
  pinnedLabel: RefObject<HTMLSpanElement | null>;
  /** Unseen text and a button's box: they follow the language, the fonts and
   *  the text size, also for the tools that do not stand in the bar. */
  probe: RefObject<HTMLSpanElement | null>;
  probeButton: RefObject<HTMLSpanElement | null>;
  /** The button that holds the tools without room. */
  more: RefObject<HTMLButtonElement | null>;
};

type UseToolbarFitOptions = {
  refs: ToolbarFitRefs;
  /** The most important entry first. */
  ranked: readonly ToolbarRankEntry[];
};

type ToolbarFit = {
  /** How many of `ranked` stand in the bar, counted from the front. */
  fitting: number;
  /** For the bar: follow the focus, which a tool takes along as it leaves. */
  onFocusCapture: (event: FocusEvent<HTMLElement>) => void;
  onBlurCapture: () => void;
};

/**
 * How many of `ranked` stand in the bar. Every tool is drawn once to read its
 * width, which is kept while it is away; the answer is settled before the
 * browser paints. A change of language, fonts or text size makes the kept
 * widths wrong, so then every tool is read again.
 */
export const useToolbarFit = ({
  refs,
  ranked,
}: UseToolbarFitOptions): ToolbarFit => {
  const [fitting, setFitting] = useState(ranked.length);
  const widths = useRef(new Map<string, number>());
  const probed = useRef<number | null>(null);
  const focused = useRef<Element | null>(null);
  // The list is new on every render; it matters only when its tools change.
  const key = ranked
    .map((entry) => (entry.type === "tool" ? entry.id : ""))
    .join(" ");
  const [kept, setKept] = useState({ key, ranked });
  if (kept.key !== key) setKept({ key, ranked });
  const entries = kept.ranked;

  useLayoutEffect(() => {
    const bar = refs.bar.current;
    if (bar === null) return undefined;

    const settle = () => {
      const probe = widthOf(refs.probe.current);
      if (probed.current !== probe) {
        probed.current = probe;
        widths.current.clear();
      }
      for (const tool of bar.children) {
        const id = tool.getAttribute(TOOLBAR_TOOL_ATTRIBUTE);
        if (id !== null && tool instanceof HTMLElement) {
          widths.current.set(id, widthOf(tool));
        }
      }
      const isUnread = entries.some(
        (entry) => entry.type === "tool" && !widths.current.has(entry.id),
      );
      if (isUnread) {
        setFitting(entries.length);
        return;
      }
      const { paddingInlineStart, paddingInlineEnd } = getComputedStyle(bar);
      const padding =
        (Number.parseFloat(paddingInlineStart) || 0) +
        (Number.parseFloat(paddingInlineEnd) || 0);
      const label = widthOf(refs.pinnedLabel.current);
      const pinned = refs.pinned.current;
      const isLabelDrawn = pinned?.dataset["labelled"] === "true";
      const pinnedWidth =
        pinned === null
          ? 0
          : widthOf(pinned) - (isLabelDrawn ? label : 0) + TOOLBAR_GAP_PX;
      setFitting(
        // Without a layout engine nothing has a width, and everything stands.
        bar.clientWidth === 0
          ? entries.length
          : fitToolbar({
              available: bar.clientWidth - padding,
              pinned: pinnedWidth,
              more: widthOf(refs.probeButton.current),
              ranked: entries.map((entry) =>
                entry.type === "label"
                  ? { type: "label", width: label }
                  : {
                      type: "tool",
                      section: entry.section,
                      width: widths.current.get(entry.id) ?? 0,
                    },
              ),
            }),
      );
    };

    settle();
    const observer = new ResizeObserver(settle);
    observer.observe(bar);
    for (const element of [
      refs.probe.current,
      refs.probeButton.current,
      refs.pinnedLabel.current,
      ...entries
        .slice(0, fitting)
        .map((entry) =>
          entry.type === "tool" ? toolElement(bar, entry.id) : null,
        ),
    ]) {
      if (element !== null) observer.observe(element);
    }
    return () => observer.disconnect();
  }, [refs, entries, fitting]);

  // A tool that leaves the bar takes the focus with it; the button that now
  // holds it takes over, so the keyboard does not start from the page's top.
  // React reports no blur for an element it removes, so the ref still names it.
  useLayoutEffect(() => {
    const lost = focused.current;
    if (lost === null || lost.isConnected) return;
    focused.current = null;
    refs.more.current?.focus({ preventScroll: true });
  });

  return {
    fitting,
    onFocusCapture: ({ currentTarget, target }) => {
      focused.current = currentTarget.contains(target) ? target : null;
    },
    onBlurCapture: () => {
      focused.current = null;
    },
  };
};
