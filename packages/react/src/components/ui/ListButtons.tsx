/**
 * List formatting buttons: bullet, numbered, indent, outdent.
 */

import type { MouseEvent, ReactNode } from "react";

import {
  IndentDecreaseIcon,
  IndentIncreaseIcon,
  ListIcon,
  ListOrderedIcon,
} from "lucide-react";
import type { JSX } from "react/jsx-runtime";
import { useTranslations } from "use-intl";

import {
  type ListState,
  listStateLevel,
  NO_LIST_STATE,
} from "@stll/folio-core/prosemirror";

import { cn } from "../../lib/utils";
import { ControlReasonHint } from "../../ui/control-reason-hint";
import {
  INERT_CONTROL_CLASS,
  readOnlyButtonProps,
  type ReadOnlyGate,
} from "../toolbarReadOnly";

// The union lives in core, where both adapters read it from; this module
// re-exports it so the toolbar keeps importing its list contract from the
// component that renders it.
export type { ListState, ListType } from "@stll/folio-core/prosemirror";

export type ListButtonsProps = {
  listState?: ListState;
  onBulletList?: () => void;
  onNumberedList?: () => void;
  onIndent?: () => void;
  onOutdent?: () => void;
  readOnlyGate?: ReadOnlyGate | null | undefined;
  showIndentButtons?: boolean;
  compact?: boolean;
  hasIndent?: boolean;
};

export const createDefaultListState = (): ListState => NO_LIST_STATE;

const ICON_SIZE = 16;

const btnCls = (active: boolean, inert: boolean, compact: boolean) =>
  cn(
    "flex items-center justify-center rounded transition-colors",
    compact ? "size-7" : "size-8",
    active
      ? "bg-[var(--doc-primary-light)] text-[var(--doc-text)]"
      : "text-[var(--doc-text-muted)] hover:bg-[var(--doc-primary-light)]",
    inert && INERT_CONTROL_CLASS,
  );

type ListButtonProps = {
  label: string;
  /** Pressed state of a toggle; omit for a plain action. */
  pressed?: boolean | undefined;
  active: boolean;
  compact: boolean;
  onClick: (() => void) | undefined;
  /** Nothing to act on, editable or not: stays natively disabled. */
  unavailable: boolean;
  readOnlyGate: ReadOnlyGate | null | undefined;
  children: ReactNode;
};

const preventMouseDownDefault = (event: MouseEvent) => event.preventDefault();

function ListButton({
  label,
  pressed,
  active,
  compact,
  onClick,
  unavailable,
  readOnlyGate,
  children,
}: ListButtonProps): JSX.Element {
  const gate = unavailable ? null : (readOnlyGate ?? null);
  const gated = gate === null ? null : readOnlyButtonProps(gate);
  // One shape in every state: a button that becomes gated (or editable)
  // under focus must stay the same element, so the hint is a sibling that
  // comes and goes beside it. The name hint (`title`) only while ungated.
  const stateProps =
    gated === null
      ? { disabled: unavailable, onClick, title: label }
      : {
          "aria-disabled": gated["aria-disabled"],
          onClick: gated.onClick,
          onKeyDown: gated.onKeyDown,
        };
  return (
    <>
      <button
        type="button"
        aria-label={label}
        aria-pressed={pressed}
        className={btnCls(active, gated !== null || unavailable, compact)}
        onMouseDown={preventMouseDownDefault}
        {...stateProps}
      >
        {children}
      </button>
      {gated !== null && (
        <ControlReasonHint reason={gated.disabledReason} label={label} />
      )}
    </>
  );
}

export function ListButtons({
  listState,
  onBulletList,
  onNumberedList,
  onIndent,
  onOutdent,
  readOnlyGate,
  showIndentButtons = true,
  compact = false,
  hasIndent = false,
}: ListButtonsProps): JSX.Element {
  const t = useTranslations("folio");
  const isBullet = listState?.type === "bullet";
  const isNumbered = listState?.type === "numbered";
  const canOutdent = listStateLevel(listState) > 0 || hasIndent;

  return (
    <div
      className="inline-flex items-center gap-1"
      role="group"
      aria-label={t("listFormatting")}
    >
      <ListButton
        label={t("bulletList")}
        pressed={isBullet}
        active={isBullet}
        compact={compact}
        onClick={onBulletList}
        unavailable={false}
        readOnlyGate={readOnlyGate}
      >
        <ListIcon size={ICON_SIZE} />
      </ListButton>
      <ListButton
        label={t("numberedList")}
        pressed={isNumbered}
        active={isNumbered}
        compact={compact}
        onClick={onNumberedList}
        unavailable={false}
        readOnlyGate={readOnlyGate}
      >
        <ListOrderedIcon size={ICON_SIZE} />
      </ListButton>
      {showIndentButtons && (
        <>
          <span
            className="mx-1.5 h-5 w-px bg-[var(--doc-border)]"
            role="separator"
          />
          <ListButton
            label={t("decreaseIndent")}
            active={false}
            compact={compact}
            onClick={onOutdent}
            unavailable={!canOutdent}
            readOnlyGate={readOnlyGate}
          >
            <IndentDecreaseIcon size={ICON_SIZE} />
          </ListButton>
          <ListButton
            label={t("increaseIndent")}
            active={false}
            compact={compact}
            onClick={onIndent}
            unavailable={false}
            readOnlyGate={readOnlyGate}
          >
            <IndentIncreaseIcon size={ICON_SIZE} />
          </ListButton>
        </>
      )}
    </div>
  );
}
