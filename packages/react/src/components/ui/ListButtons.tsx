/**
 * List formatting buttons: bullet, numbered, indent, outdent.
 */

import type { KeyboardEvent, MouseEvent } from "react";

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

type ListButtonActionProps = {
  className: string;
  disabled: boolean;
  onClick: ((event: MouseEvent) => void) | undefined;
  onKeyDown?: (event: KeyboardEvent) => void;
  title: string;
  "aria-disabled"?: true;
};

type ListButtonActionOptions = {
  label: string;
  active: boolean;
  compact: boolean;
  onClick: (() => void) | undefined;
  /** Nothing to act on, editable or not: stays natively disabled. */
  unavailable: boolean;
  readOnlyGate: ReadOnlyGate | null | undefined;
};

const listButtonActionProps = ({
  label,
  active,
  compact,
  onClick,
  unavailable,
  readOnlyGate,
}: ListButtonActionOptions): ListButtonActionProps => {
  if (!unavailable && readOnlyGate) {
    return {
      ...readOnlyButtonProps(readOnlyGate, label),
      className: btnCls(active, true, compact),
      disabled: false,
    };
  }
  return {
    className: btnCls(active, unavailable, compact),
    disabled: unavailable,
    onClick,
    title: label,
  };
};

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
      <button
        aria-label={t("bulletList")}
        aria-pressed={isBullet}
        {...listButtonActionProps({
          label: t("bulletList"),
          active: isBullet,
          compact,
          onClick: onBulletList,
          unavailable: false,
          readOnlyGate,
        })}
        onMouseDown={(e) => e.preventDefault()}
        type="button"
      >
        <ListIcon size={ICON_SIZE} />
      </button>
      <button
        aria-label={t("numberedList")}
        aria-pressed={isNumbered}
        {...listButtonActionProps({
          label: t("numberedList"),
          active: isNumbered,
          compact,
          onClick: onNumberedList,
          unavailable: false,
          readOnlyGate,
        })}
        onMouseDown={(e) => e.preventDefault()}
        type="button"
      >
        <ListOrderedIcon size={ICON_SIZE} />
      </button>
      {showIndentButtons && (
        <>
          <span
            className="mx-1.5 h-5 w-px bg-[var(--doc-border)]"
            role="separator"
          />
          <button
            aria-label={t("decreaseIndent")}
            {...listButtonActionProps({
              label: t("decreaseIndent"),
              active: false,
              compact,
              onClick: onOutdent,
              unavailable: !canOutdent,
              readOnlyGate,
            })}
            onMouseDown={(e) => e.preventDefault()}
            type="button"
          >
            <IndentDecreaseIcon size={ICON_SIZE} />
          </button>
          <button
            aria-label={t("increaseIndent")}
            {...listButtonActionProps({
              label: t("increaseIndent"),
              active: false,
              compact,
              onClick: onIndent,
              unavailable: false,
              readOnlyGate,
            })}
            onMouseDown={(e) => e.preventDefault()}
            type="button"
          >
            <IndentIncreaseIcon size={ICON_SIZE} />
          </button>
        </>
      )}
    </div>
  );
}
