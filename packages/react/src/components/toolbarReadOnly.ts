import { type KeyboardEvent, type MouseEvent, useMemo } from "react";

import { useTranslations } from "use-intl";

import {
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import {
  isButtonActivationKey,
  refuseReadOnlyKey,
} from "@stll/folio-core/paged-layout/readOnlyEditAttempt";

/**
 * What an edit control does while read-only: it stays focusable and hoverable
 * (`aria-disabled`, never native `disabled`), describes `description`, and
 * calls `onEditAttempt` in place of its action.
 */
export type ReadOnlyGate = {
  description: string;
  onEditAttempt: () => void;
};

export const useReadOnlyGate = (
  readOnly: ToolbarReadOnly | null | undefined,
): ReadOnlyGate | null => {
  const t = useTranslations("folio");
  const reason = readOnly?.reason;
  const onEditAttempt = readOnly?.onEditAttempt;
  return useMemo(
    () =>
      reason === undefined || onEditAttempt === undefined
        ? null
        : {
            description: t(READ_ONLY_REASON_MESSAGE_KEY[reason]),
            onEditAttempt,
          },
    [onEditAttempt, reason, t],
  );
};

/** Inert look shared by natively disabled and read-only gated controls. */
export const INERT_CONTROL_CLASS =
  "cursor-not-allowed text-[var(--doc-text-subtle)] opacity-[0.16] disabled:hover:bg-transparent disabled:hover:text-[var(--doc-text-subtle)] aria-disabled:hover:bg-transparent aria-disabled:hover:text-[var(--doc-text-subtle)]";

type GatedButtonProps = {
  "aria-disabled": true;
  title: string;
  onClick: (event: MouseEvent) => void;
  onKeyDown: (event: KeyboardEvent) => void;
};

/**
 * Native `<button>` attributes for an edit control while read-only. The
 * tooltip keeps the control's own title (name, shortcut) on the first line and
 * gives the reason on the second. One press is one attempt: the second click
 * of a double-click is not reported again, and Enter or Space is refused at
 * keydown (so no click follows) once per press, however long it is held.
 */
export const readOnlyButtonProps = (
  gate: ReadOnlyGate,
  title: string | undefined,
): GatedButtonProps => ({
  "aria-disabled": true,
  title:
    title === undefined || title === ""
      ? gate.description
      : `${title}\n${gate.description}`,
  onClick: (event) => {
    if (event.detail > 1) return;
    gate.onEditAttempt();
  },
  onKeyDown: (event) => {
    if (isButtonActivationKey(event)) {
      refuseReadOnlyKey(event, gate.onEditAttempt);
    }
  },
});
