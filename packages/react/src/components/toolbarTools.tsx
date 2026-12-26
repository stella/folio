/**
 * One tool of the toolbar, and the two places it can stand: in the bar, or as
 * a named row of the "…" popup while the bar has no room for it. Both draw the
 * same control, so nothing can be done in one place only.
 */

import {
  type JSX,
  type MouseEvent,
  type ReactNode,
  useCallback,
  useMemo,
} from "react";

import { cn } from "../lib/utils";
import { useFolioUI } from "../ui/folio-ui";
import { CheckIcon } from "./editorIcons";
import {
  KeepFocusAcrossSwap,
  ToolbarButton,
  ToolbarGroup,
} from "./toolbarPrimitives";
import type { ReadOnlyGate } from "./toolbarReadOnly";
import { TOOLBAR_TOOL_ATTRIBUTE } from "./useToolbarFit";

export type ToolbarAction = {
  label: string;
  /** The name read aloud, where it says more than `label`, such as a count. */
  ariaLabel?: string | undefined;
  /** The name with its shortcut. */
  title?: string | undefined;
  icon: ReactNode;
  onSelect: () => void;
  onDoubleClick?: (() => void) | undefined;
  /** Pressed state of a toggle; omit for a plain action. */
  active?: boolean | undefined;
  disabled?: boolean | undefined;
  disabledReason?: string | undefined;
  readOnlyGate?: ReadOnlyGate | null | undefined;
  testId?: string | undefined;
  /** Shown after the name, such as a count. */
  badge?: ReactNode;
  /**
   * What a press leaves behind: `stay` keeps the "…" popup for the next
   * press, `editor` closes it and goes back to the text, `elsewhere` closes it
   * and leaves the focus to what the action opens.
   */
  after: "stay" | "editor" | "elsewhere";
};

export type ToolbarTool = {
  id: string;
  label: string;
  icon: ReactNode;
  content:
    | {
        type: "control";
        control: ReactNode;
        /** Gives up width in a narrow row, before the row's name does. */
        isFlexible?: true;
      }
    | { type: "actions"; actions: readonly ToolbarAction[] }
    /** Whatever a host adds: it wraps within a popup's row of its own. */
    | { type: "host"; control: ReactNode };
};

const stopPropagation = (event: MouseEvent) => event.stopPropagation();

const stopFocusOut = (event: FocusEvent) => event.stopPropagation();

/**
 * Run an action of the popup, which works on the text and may take the focus
 * there. `control`, which had it, takes it back for the next press; the popup
 * is not told of the way there and back, since it closes when the focus leaves
 * it.
 */
const runKeepingFocus = (control: HTMLElement, run: () => void) => {
  control.addEventListener("focusout", stopFocusOut);
  try {
    run();
  } finally {
    control.removeEventListener("focusout", stopFocusOut);
  }
  control.focus({ preventScroll: true });
};

/** The "…" popup as the bar's commands know it: open, or not there. */
export const createPopupFocus = () => {
  let popup: HTMLElement | null = null;
  const isOpen = () => popup !== null;
  return {
    attach: (element: HTMLElement | null) => {
      popup = element;
    },
    isOpen,
    /** Run a command on the text; an open popup keeps the focus it has. */
    run: (command: () => void) => {
      const control = isOpen() ? document.activeElement : null;
      if (control instanceof HTMLElement) runKeepingFocus(control, command);
      else command();
    },
  };
};

type ActionButtonProps = {
  action: ToolbarAction;
  toolId: string;
  /** `bar`: an icon in the bar; `icon`: one of several in a popup's row;
   *  `row`: a whole row of the popup, with its name. */
  look: "bar" | "icon" | "row";
};

const ActionButton = ({
  action,
  toolId,
  look,
}: ActionButtonProps): JSX.Element => {
  const { Close: PopoverClose } = useFolioUI().Popover;
  const isRow = look === "row";
  const isKept = look !== "bar" && action.after === "stay";
  const { onSelect } = action;
  const handleClick = useCallback(
    (event: MouseEvent<HTMLElement>) => {
      if (isKept) runKeepingFocus(event.currentTarget, onSelect);
      else onSelect();
    },
    [isKept, onSelect],
  );
  const button = useMemo(
    () => (
      <ToolbarButton
        active={action.active}
        isActiveShown={!isRow}
        ariaLabel={action.ariaLabel ?? action.label}
        className={cn(
          isRow && "h-9 w-full justify-start gap-2.5 px-2 text-sm",
          !isRow && action.badge !== undefined && "w-auto min-w-8 gap-1 px-1.5",
        )}
        disabled={action.disabled}
        disabledReason={action.disabledReason}
        onClick={handleClick}
        onDoubleClick={action.onDoubleClick}
        // The bar hands the focus back to the text after a press.
        onMouseUp={action.after === "elsewhere" ? stopPropagation : undefined}
        readOnlyGate={action.readOnlyGate}
        testId={action.testId}
        title={action.title ?? action.label}
        {...(look !== "bar" && { [TOOLBAR_TOOL_ATTRIBUTE]: toolId })}
      >
        {action.icon}
        {isRow && (
          <span className="flex-1 truncate text-start">{action.label}</span>
        )}
        {action.badge}
        {isRow && action.active === true && (
          <CheckIcon className="shrink-0" size={16} />
        )}
      </ToolbarButton>
    ),
    [action, handleClick, isRow, look, toolId],
  );
  // A press that is refused says why, so the popup stays under it.
  const isRefused =
    action.disabledReason !== undefined ||
    (action.readOnlyGate ?? null) !== null;
  if (look === "bar" || action.after === "stay") return button;
  return (
    <KeepFocusAcrossSwap swapped={isRefused}>
      {isRefused ? button : <PopoverClose render={button} />}
    </KeepFocusAcrossSwap>
  );
};

/** A tool as it stands in the bar. Several buttons share the tool's name; a
 *  single one carries it itself. */
export const BarTool = ({ tool }: { tool: ToolbarTool }): JSX.Element => {
  if (tool.content.type !== "actions") {
    return <>{tool.content.control}</>;
  }
  const buttons = tool.content.actions.map((action) => (
    <ActionButton
      action={action}
      key={action.label}
      look="bar"
      toolId={tool.id}
    />
  ));
  return buttons.length === 1 ? (
    <>{buttons}</>
  ) : (
    <ToolbarGroup label={tool.label}>{buttons}</ToolbarGroup>
  );
};

const isFlexible = ({ content }: ToolbarTool): boolean =>
  content.type === "control" && content.isFlexible === true;

type ToolbarRowProps = {
  label: string;
  tools: readonly [ToolbarTool, ...ToolbarTool[]];
};

/** Tools without room in the bar, as one row of the "…" popup. */
export const ToolbarRow = ({ label, tools }: ToolbarRowProps): JSX.Element => {
  const [first] = tools;
  const only = useMemo(() => {
    if (tools.length > 1 || first.content.type !== "actions") return undefined;
    return first.content.actions.length === 1
      ? first.content.actions[0]
      : undefined;
  }, [first, tools]);
  if (only !== undefined) {
    return <ActionButton action={only} look="row" toolId={first.id} />;
  }
  if (first.content.type === "host") {
    return (
      <div
        aria-label={label}
        className="folio-toolbar-host flex w-full min-w-0 flex-wrap items-center gap-1 px-2 py-1"
        role="group"
        {...{ [TOOLBAR_TOOL_ATTRIBUTE]: first.id }}
      >
        {first.content.control}
      </div>
    );
  }
  return (
    <div
      aria-label={label}
      className="folio-toolbar-row flex min-h-9 items-center gap-2.5 ps-2 text-sm text-[var(--doc-text)]"
      role="group"
    >
      <span aria-hidden="true" className="flex w-4 shrink-0 justify-center">
        {first.icon}
      </span>
      <span aria-hidden="true" className="folio-toolbar-row-name truncate">
        {label}
      </span>
      <div
        className={cn(
          "flex items-center justify-end gap-0.5",
          tools.some(isFlexible) ? "min-w-0" : "shrink-0",
        )}
      >
        {tools.map((tool) =>
          tool.content.type === "actions" ? (
            tool.content.actions.map((action) => (
              <ActionButton
                action={action}
                key={action.label}
                look="icon"
                toolId={tool.id}
              />
            ))
          ) : (
            <div
              className={cn(
                "flex items-center gap-0.5",
                isFlexible(tool) ? "min-w-0" : "shrink-0",
              )}
              key={tool.id}
              {...{ [TOOLBAR_TOOL_ATTRIBUTE]: tool.id }}
            >
              {tool.content.control}
            </div>
          ),
        )}
      </div>
    </div>
  );
};
