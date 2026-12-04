import { computed, type ComputedRef } from "vue";

import {
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import { isReadOnlyEditKey } from "@stll/folio-core/paged-layout/readOnlyEditAttempt";

import { useTranslation } from "../i18n";

/**
 * What an edit control does while read-only: it stays focusable and hoverable
 * (`aria-disabled`, never native `disabled`), describes `description`, and
 * calls `onEditAttempt` in place of its action. Mirrors React's
 * `toolbarReadOnly.ts`.
 */
export type ReadOnlyGate = {
  description: string;
  onEditAttempt: () => void;
};

export const useReadOnlyGate = (
  readOnly: () => ToolbarReadOnly | null | undefined,
): ComputedRef<ReadOnlyGate | null> => {
  const { t } = useTranslation();
  return computed(() => {
    const current = readOnly();
    return current === null || current === undefined
      ? null
      : {
          description: t(READ_ONLY_REASON_MESSAGE_KEY[current.reason]),
          onEditAttempt: current.onEditAttempt,
        };
  });
};

/**
 * The tooltip of a gated control: its own title (name, shortcut) on the first
 * line, the reason on the second.
 */
export const gatedTitle = (
  gate: ReadOnlyGate,
  title: string | undefined,
): string =>
  title === undefined || title === ""
    ? gate.description
    : `${title}\n${gate.description}`;

type GatedButtonAttrs = {
  title: string | undefined;
  "aria-disabled"?: "true";
};

/** `title` and `aria-disabled` of a button that is gated while `gate` is set. */
export const gatedButtonAttrs = (
  gate: ReadOnlyGate | null,
  title: string | undefined,
): GatedButtonAttrs =>
  gate === null
    ? { title }
    : { title: gatedTitle(gate, title), "aria-disabled": "true" };

/**
 * A press on a gated control. One press is one attempt: the second click of a
 * double-click is not reported again.
 */
export const reportGatedPress = (
  gate: ReadOnlyGate,
  event: MouseEvent,
): void => {
  if (event.detail > 1) return;
  gate.onEditAttempt();
};

/**
 * An editing shortcut pressed on a read-only toolbar (focus rests on a gated
 * control, not in the document) reports one attempt; a held key's repeats do
 * not. Unmodified keys are left alone: Enter and Space activate the focused
 * control, which reports through its click.
 */
export const reportGatedShortcut = (
  gate: ReadOnlyGate,
  event: KeyboardEvent,
): void => {
  if (!(event.ctrlKey || event.metaKey) || !isReadOnlyEditKey(event)) return;
  event.preventDefault();
  if (!event.repeat) gate.onEditAttempt();
};
