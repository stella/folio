import { computed, type ComputedRef, ref, watch } from "vue";

import {
  READ_ONLY_REASON_MESSAGE_KEY,
  type ToolbarReadOnly,
} from "@stll/folio-core/managers/EditorModeManager";
import { isFocusInInputLike } from "@stll/folio-core/managers/editorShortcuts";
import {
  isButtonActivationKey,
  isReadOnlyEditKey,
  refuseReadOnlyKey,
} from "@stll/folio-core/paged-layout/readOnlyEditAttempt";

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

type GatedButtonAttrs =
  | { title: string | undefined }
  | {
      title: string;
      "aria-disabled": "true";
      onKeydown: (event: KeyboardEvent) => void;
    };

/**
 * Attributes of a button that is gated while `gate` is set: its tooltip,
 * `aria-disabled`, and the keyboard press. Enter or Space is refused at
 * keydown, so no click follows, and reports once per press however long it
 * is held.
 */
export const gatedButtonAttrs = (
  gate: ReadOnlyGate | null,
  title: string | undefined,
): GatedButtonAttrs =>
  gate === null
    ? { title }
    : {
        title: gatedTitle(gate, title),
        "aria-disabled": "true",
        onKeydown: (event) => {
          if (isButtonActivationKey(event)) {
            refuseReadOnlyKey(event, gate.onEditAttempt);
          }
        },
      };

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
 * control, not in the document) is refused. Unmodified keys are left alone:
 * Enter and Space belong to the focused control. Host text entry in the
 * toolbar keeps its keys; the toolbar's own text entry (the font-size field,
 * a native style select) is swapped for a stand-in while read-only, so any
 * text entry here is the host's.
 */
export const reportGatedShortcut = (
  gate: ReadOnlyGate,
  event: KeyboardEvent,
): void => {
  if (isFocusInInputLike(event.target, null)) return;
  if (!(event.ctrlKey || event.metaKey) || !isReadOnlyEditKey(event)) return;
  refuseReadOnlyKey(event, gate.onEditAttempt);
};

/**
 * The open state of a gated picker's panel. It reads closed while read-only,
 * and an open request from the popover (a host popover that toggles itself
 * from its trigger) is dropped then, so no panel opens behind the gate.
 */
export const useGatedOpen = (gate: () => ReadOnlyGate | null) => {
  const requested = ref(false);
  watch(gate, (next) => {
    if (next !== null) requested.value = false;
  });
  return computed({
    get: () => requested.value && gate() === null,
    set: (open: boolean) => {
      requested.value = open && gate() === null;
    },
  });
};

const FOCUS_RESTORE_ATTRIBUTE = "data-folio-focus-restore";

/**
 * Moves focus to `control` as a restore, not a user's move: a control that
 * opens a popup on focus checks {@link isFocusRestore} and stays closed.
 */
export const restoreFocus = (control: HTMLElement): void => {
  control.setAttribute(FOCUS_RESTORE_ATTRIBUTE, "");
  control.focus();
  control.removeAttribute(FOCUS_RESTORE_ATTRIBUTE);
};

export const isFocusRestore = (event: FocusEvent): boolean =>
  event.target instanceof HTMLElement &&
  event.target.hasAttribute(FOCUS_RESTORE_ATTRIBUTE);
