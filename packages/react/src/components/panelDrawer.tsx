/**
 * The shared behaviour of a panel opened as a drawer over the page: a scrim
 * that closes it on an outside press, Escape that closes it, and focus that
 * moves into the drawer when it opens and back to where it came from when it
 * closes.
 */

import { type JSX, type RefObject, useEffect, useRef } from "react";

const FOCUSABLE =
  'button:not([disabled]), [href], input:not([disabled]), textarea:not([disabled]), select:not([disabled]), [tabindex]:not([tabindex="-1"])';

/**
 * What a drawer focuses when it opens: its current item (else the list's tab
 * stop, else its first control), or the drawer itself, for one whose controls
 * are scattered down the document.
 */
export type DrawerInitialFocus = "item" | "container";

const LIST_TAB_STOP =
  ':is(ol, ul) :is(button, [href], [tabindex]):not([tabindex="-1"])';

const initialFocusTarget = (
  container: HTMLElement,
  initial: DrawerInitialFocus,
): HTMLElement => {
  if (initial === "container") {
    return container;
  }
  return (
    container.querySelector<HTMLElement>('[aria-current="true"]') ??
    container.querySelector<HTMLElement>(LIST_TAB_STOP) ??
    container.querySelector<HTMLElement>(FOCUSABLE) ??
    container
  );
};

/** The toolbar's "…" button. */
export const MORE_TOOLS_TEST_ID = "toolbar-more";

/**
 * While `onClose` is set, `container` is an open drawer: focus moves into it,
 * Escape calls `onClose`, and once it closes focus returns to what had it
 * before, if that is still in the document.
 */
type UseDrawerFocusOptions = {
  container: RefObject<HTMLElement | null>;
  onClose: (() => void) | null;
  initial?: DrawerInitialFocus;
  /** Preferred restore target when an opening control was replaced during open. */
  returnFocusTarget?: () => HTMLElement | null;
};

export const useDrawerFocus = (options: UseDrawerFocusOptions): void => {
  const { container, onClose, returnFocusTarget } = options;
  const initial = options.initial ?? "item";
  const onCloseRef = useRef(onClose);
  useEffect(() => {
    onCloseRef.current = onClose;
  }, [onClose]);
  const active = onClose !== null;

  useEffect(() => {
    if (!active) {
      return undefined;
    }
    const previous =
      document.activeElement instanceof HTMLElement
        ? document.activeElement
        : null;
    const element = container.current;
    const editor = element?.closest(".folio-editor");
    if (element) {
      initialFocusTarget(element, initial).focus({ preventScroll: true });
    }
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) {
        return;
      }
      event.preventDefault();
      onCloseRef.current?.();
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      document.removeEventListener("keydown", handleKeyDown);
      const returnTarget = returnFocusTarget?.();
      const target = returnTarget?.isConnected ? returnTarget : previous;
      if (target?.isConnected) {
        target.focus({ preventScroll: true });
        return;
      }
      // A control in the toolbar's "…" popup went with the popup, whose own
      // button takes the focus instead.
      editor
        ?.querySelector<HTMLElement>(`[data-testid="${MORE_TOOLS_TEST_ID}"]`)
        ?.focus({ preventScroll: true });
    };
  }, [active, container, initial, returnFocusTarget]);
};

type PanelScrimProps = {
  onDismiss: () => void;
};

/** Dims the page under an open drawer; pressing it closes the drawer. */
export const PanelScrim = ({ onDismiss }: PanelScrimProps): JSX.Element => {
  // Escape closes the drawer for keyboard users; the scrim is the pointer's
  // equivalent, hidden from assistive technology like any backdrop.
  return (
    // oxlint-disable-next-line jsx-a11y/no-static-element-interactions -- backdrop; Escape is the keyboard path
    <div
      aria-hidden="true"
      className="folio-panel-scrim"
      data-testid="folio-panel-scrim"
      onMouseDown={(event) => {
        event.preventDefault();
        onDismiss();
      }}
    />
  );
};
