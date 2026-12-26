import {
  type FocusEvent,
  type RefObject,
  useLayoutEffect,
  useRef,
  useState,
} from "react";

import type { PopupDirection } from "../ui/popupDirection";
import { fitToolbar, TOOLBAR_GAP_PX } from "./toolbarFit";

/** Marks a tool in the bar with its id, so its width can be read. */
export const TOOLBAR_TOOL_ATTRIBUTE = "data-folio-tool";

export type ToolbarRankEntry =
  { type: "tool"; id: string; section: string } | { type: "label" };

/** The words of the control that always stands. */
export const TOOLBAR_LABEL_ID = Symbol("toolbar label");
type ToolbarEntryId = string | typeof TOOLBAR_LABEL_ID;

const entryId = (entry: ToolbarRankEntry): ToolbarEntryId =>
  entry.type === "label" ? TOOLBAR_LABEL_ID : entry.id;

const NONE_HIDDEN: ReadonlySet<ToolbarEntryId> = new Set();

/** A width is read in whole pixels, so half a pixel may be missing from it. */
const ROUNDING_PX = 0.5;

const widthOf = (element: HTMLElement | null): number =>
  element === null || element.offsetWidth === 0
    ? 0
    : element.offsetWidth + ROUNDING_PX;

const toolElement = (bar: HTMLElement, id: string): Element | null =>
  bar.querySelector(`:scope > [${TOOLBAR_TOOL_ATTRIBUTE}="${CSS.escape(id)}"]`);

const CONTROLS = "button, input, select, textarea, [role=combobox], [tabindex]";

const controlsIn = (scope: Element | null): HTMLElement[] => [
  ...(scope?.querySelectorAll<HTMLElement>(CONTROLS) ?? []),
];

/** The controls of a tool in the popup, where each button of a tool carries
 *  its id itself. */
const popupControls = (popup: HTMLElement | null, id: string): HTMLElement[] =>
  [
    ...(popup?.querySelectorAll<HTMLElement>(
      `[${TOOLBAR_TOOL_ATTRIBUTE}="${CSS.escape(id)}"]`,
    ) ?? []),
  ].flatMap((element) =>
    element.matches(CONTROLS) ? [element] : controlsIn(element),
  );

const nameOf = (control: Element | undefined): string | null =>
  control?.getAttribute("aria-label") ?? null;

/** The one of a tool's `controls` that takes over from `lost`: the one in its
 *  place, or the one of its name where that place has another name now. */
const heirAmong = (
  controls: readonly HTMLElement[],
  { name, place }: FocusedControl,
): HTMLElement | undefined => {
  const inPlace = controls.at(Math.max(place, 0));
  if (name === null || nameOf(inPlace) === name) return inPlace ?? controls[0];
  return (
    controls.find((control) => nameOf(control) === name) ??
    inPlace ??
    controls.at(0)
  );
};

/** The next control that takes the focus, after `control` or else before it. */
const nextAvailable = (control: Element): HTMLElement | undefined => {
  const controls = controlsIn(control.closest("[data-folio-toolbar]"));
  const place = controls.findIndex((candidate) => candidate === control);
  const isAvailable = (candidate: HTMLElement) =>
    candidate.tabIndex >= 0 && !candidate.matches(":disabled");
  return (
    controls.slice(place + 1).find(isAvailable) ??
    controls.slice(0, Math.max(place, 0)).findLast(isAvailable)
  );
};

/** The control that has the focus, and the tool it belongs to. */
type FocusedControl = {
  element: Element;
  toolId: string | null;
  name: string | null;
  /** Its place among the controls of the tool; -1 where it is the tool. */
  place: number;
};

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
  /** The tools it holds, while its popup is open. */
  popup: RefObject<HTMLElement | null>;
};

type UseToolbarFitOptions = {
  refs: ToolbarFitRefs;
  /** The most important entry first. */
  ranked: readonly ToolbarRankEntry[];
  /** The "…" button also holds tools that never stand in the bar. */
  isMorePinned: boolean;
};

type ToolbarFit = {
  /** The way the bar reads, for the popups it opens. */
  direction: PopupDirection;
  /** Entries of `ranked` without room in the bar. */
  hidden: ReadonlySet<ToolbarEntryId>;
  /** For the bar and, through React, its popup: follow the focus, which a tool
   *  takes along as it moves from one to the other. */
  onFocusCapture: (event: FocusEvent<HTMLElement>) => void;
  onBlurCapture: () => void;
};

/**
 * Which of `ranked` have no room in the bar. Every tool is drawn once to read its
 * width, which is kept while it is away; the answer is settled before the
 * browser paints. A change of language, fonts or text size makes the kept
 * widths wrong, so then every tool is read again.
 *
 * The answer names tools and is no count: when a tool joins or leaves the list,
 * the others stay where they are, and keep their elements and the focus.
 */
export const useToolbarFit = ({
  refs,
  ranked,
  isMorePinned,
}: UseToolbarFitOptions): ToolbarFit => {
  const [hidden, setHidden] = useState(NONE_HIDDEN);
  const [direction, setDirection] = useState<PopupDirection>("ltr");
  const widths = useRef(new Map<string, number>());
  const probed = useRef<number | null>(null);
  const focused = useRef<FocusedControl | null>(null);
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

    const hide = (entriesOut: readonly ToolbarRankEntry[]) =>
      setHidden((current) => {
        const next = new Set(entriesOut.map(entryId));
        return next.size === current.size &&
          [...next].every((id) => current.has(id))
          ? current
          : next;
      });
    const settle = () => {
      const barStyle = getComputedStyle(bar);
      setDirection(barStyle.direction === "rtl" ? "rtl" : "ltr");
      // A page without folio's utility styles, or not yet with them, stacks the
      // tools: each is as wide as the bar, which says nothing about its room.
      if (!barStyle.display.includes("flex")) {
        hide([]);
        return;
      }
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
        hide([]);
        return;
      }
      const { paddingInlineStart, paddingInlineEnd } = barStyle;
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
      const fitting =
        // Without a layout engine nothing has a width, and everything stands.
        bar.clientWidth === 0
          ? entries.length
          : fitToolbar({
              available: bar.clientWidth - padding,
              pinned: pinnedWidth,
              more: widthOf(refs.probeButton.current),
              isMorePinned,
              ranked: entries.map((entry) =>
                entry.type === "label"
                  ? { type: "label", width: label }
                  : {
                      type: "tool",
                      section: entry.section,
                      width: widths.current.get(entry.id) ?? 0,
                    },
              ),
            });
      hide(entries.slice(fitting));
    };

    settle();
    const observer = new ResizeObserver(settle);
    observer.observe(bar);
    for (const element of [
      refs.probe.current,
      refs.probeButton.current,
      refs.pinnedLabel.current,
      ...entries
        .filter((entry) => !hidden.has(entryId(entry)))
        .map((entry) =>
          entry.type === "tool" ? toolElement(bar, entry.id) : null,
        ),
    ]) {
      if (element !== null) observer.observe(element);
    }
    return () => observer.disconnect();
  }, [refs, entries, hidden, isMorePinned]);

  // A tool that moves between the bar and the popup takes the focus along: to
  // its control in the bar or in the open popup, or to the button that now holds
  // it, so the keyboard does not start from the page's top. A tool in the popup
  // stands in the bar for a moment while its width is read, and comes back as a
  // new element. React reports no blur for an element it removes, so the ref
  // still names it.
  useLayoutEffect(() => {
    const lost = focused.current;
    if (lost === null) return;
    if (lost.element.isConnected) {
      // A press can use its own tool up, such as undoing the last edit, and a
      // disabled control keeps no focus.
      if (lost.element.matches(":disabled"))
        nextAvailable(lost.element)?.focus({ preventScroll: true });
      return;
    }
    focused.current = null;
    const bar = refs.bar.current;
    const { toolId } = lost;
    const heir =
      bar === null || toolId === null
        ? undefined
        : (heirAmong(controlsIn(toolElement(bar, toolId)), lost) ??
          heirAmong(popupControls(refs.popup.current, toolId), lost));
    (heir ?? refs.more.current)?.focus({ preventScroll: true });
  });

  return {
    direction,
    hidden,
    onFocusCapture: ({ currentTarget, target }) => {
      const tool = target.closest(`[${TOOLBAR_TOOL_ATTRIBUTE}]`);
      // A list or menu a tool opens belongs to neither.
      focused.current =
        tool === null && !currentTarget.contains(target)
          ? null
          : {
              element: target,
              toolId: tool?.getAttribute(TOOLBAR_TOOL_ATTRIBUTE) ?? null,
              name: nameOf(target),
              place: controlsIn(tool).findIndex(
                (control) => control === target,
              ),
            };
    },
    onBlurCapture: () => {
      focused.current = null;
    },
  };
};
