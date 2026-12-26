/**
 * One tool of the toolbar, and the two places it can stand: in the bar, or as
 * a named row of the "…" popup while the bar has no room for it. Both draw the
 * same control, so nothing can be done in one place only.
 */

import { type JSX, type MouseEvent, type ReactNode, useMemo } from "react";

import { cn } from "../lib/utils";
import { useFolioUI } from "../ui/folio-ui";
import { ToolbarButton, ToolbarGroup } from "./toolbarPrimitives";
import type { ReadOnlyGate } from "./toolbarReadOnly";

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
  /** Tools of one section stand together, with a line around them. */
  section: string;
  label: string;
  icon: ReactNode;
  content:
    | { type: "control"; control: ReactNode }
    | { type: "actions"; actions: readonly ToolbarAction[] };
};

const stopPropagation = (event: MouseEvent) => event.stopPropagation();

type ActionButtonProps = {
  action: ToolbarAction;
  /** `bar`: an icon in the bar; `icon`: one of several in a popup's row;
   *  `row`: a whole row of the popup, with its name. */
  look: "bar" | "icon" | "row";
};

const ActionButton = ({ action, look }: ActionButtonProps): JSX.Element => {
  const { Close: PopoverClose } = useFolioUI().Popover;
  const isRow = look === "row";
  const button = useMemo(
    () => (
      <ToolbarButton
        active={action.active}
        ariaLabel={action.ariaLabel ?? action.label}
        className={cn(
          isRow && "h-9 w-full justify-start gap-2.5 px-2 text-sm",
          !isRow && action.badge !== undefined && "w-auto min-w-8 gap-1 px-1.5",
        )}
        disabled={action.disabled}
        disabledReason={action.disabledReason}
        onClick={action.onSelect}
        onDoubleClick={action.onDoubleClick}
        // The bar hands the focus back to the text after a press.
        onMouseUp={action.after === "elsewhere" ? stopPropagation : undefined}
        readOnlyGate={action.readOnlyGate}
        testId={action.testId}
        title={action.title ?? action.label}
      >
        {action.icon}
        {isRow && (
          <span className="flex-1 truncate text-start">{action.label}</span>
        )}
        {action.badge}
      </ToolbarButton>
    ),
    [action, isRow],
  );
  // A press that is refused says why, so the popup stays under it.
  const isRefused =
    action.disabledReason !== undefined ||
    (action.readOnlyGate ?? null) !== null;
  return look === "bar" || action.after === "stay" || isRefused ? (
    button
  ) : (
    <PopoverClose render={button} />
  );
};

/** A tool as it stands in the bar. Several buttons share the tool's name; a
 *  single one carries it itself. */
export const BarTool = ({ tool }: { tool: ToolbarTool }): JSX.Element => {
  if (tool.content.type === "control") {
    return <>{tool.content.control}</>;
  }
  const buttons = tool.content.actions.map((action) => (
    <ActionButton action={action} key={action.label} look="bar" />
  ));
  return buttons.length === 1 ? (
    <>{buttons}</>
  ) : (
    <ToolbarGroup label={tool.label}>{buttons}</ToolbarGroup>
  );
};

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
    return <ActionButton action={only} look="row" />;
  }
  return (
    <div
      aria-label={label}
      className="flex min-h-9 items-center gap-2.5 ps-2 text-sm text-[var(--doc-text)]"
      role="group"
    >
      <span aria-hidden="true" className="flex w-4 shrink-0 justify-center">
        {first.icon}
      </span>
      <span aria-hidden="true" className="flex-1 truncate">
        {label}
      </span>
      <div className="flex shrink-0 items-center justify-end gap-0.5">
        {tools.map(({ content, id }) =>
          content.type === "control" ? (
            <div className="flex items-center gap-0.5" key={id}>
              {content.control}
            </div>
          ) : (
            content.actions.map((action) => (
              <ActionButton action={action} key={action.label} look="icon" />
            ))
          ),
        )}
      </div>
    </div>
  );
};
