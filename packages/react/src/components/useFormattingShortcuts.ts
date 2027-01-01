import { type RefObject, useEffect } from "react";

import { isPressTakenByHost } from "@stll/folio-core/controller/focusOutside";
import type { ToolbarReadOnly } from "@stll/folio-core/managers/EditorModeManager";
import { isFocusInInputLike } from "@stll/folio-core/managers/editorShortcuts";
import { refuseReadOnlyKey } from "@stll/folio-core/paged-layout/readOnlyEditAttempt";
import type { ParagraphAlignment } from "@stll/folio-core/types/document";

import { shouldClaimRightAlignmentShortcut } from "./formattingShortcutPolicy";
import type { FormattingAction } from "./toolbarPrimitives";

const align = (value: ParagraphAlignment): FormattingAction => ({
  type: "alignment",
  value,
});

/** What a pressed key asks for; `undefined` where it is no shortcut. */
const shortcutAction = (event: KeyboardEvent): FormattingAction | undefined => {
  if (!event.ctrlKey && !event.metaKey) return undefined;
  if (event.key === "Enter") return "insertPageBreak";
  if (event.shiftKey) {
    if (event.key === "=" || event.key === "+") return "superscript";
    if (event.key === "8") return "bulletList";
  }
  if (event.altKey) return undefined;
  switch (event.key.toLowerCase()) {
    case "b":
      return "bold";
    case "i":
      return "italic";
    case "u":
      return "underline";
    case "d":
      return "strikethrough";
    case "l":
      return align("left");
    case "e":
      return align("center");
    case "r":
      return shouldClaimRightAlignmentShortcut(event)
        ? align("right")
        : undefined;
    case "j":
      return align("both");
    case "=":
      return "subscript";
    case "]":
      return "indent";
    case "[":
      return "outdent";
    default:
      return undefined;
  }
};

type FormattingShortcutsOptions = {
  isEnabled: boolean;
  /** The document, whose keys these are. */
  editorRef: RefObject<HTMLElement | null> | undefined;
  /** The bar, or the place it loads into. */
  barRef: RefObject<HTMLElement | null>;
  readOnly: ToolbarReadOnly | null | undefined;
  onFormat: ((action: FormattingAction) => void) | undefined;
};

/** The keys that format the text. They work in the document and in the bar,
 *  and need no bar: folio's editor has them before its toolbar loads. */
export const useFormattingShortcuts = ({
  isEnabled,
  editorRef,
  barRef,
  readOnly,
  onFormat,
}: FormattingShortcutsOptions): void => {
  useEffect(() => {
    if (!isEnabled) return undefined;
    const handleKeyDown = (event: KeyboardEvent) => {
      if (isPressTakenByHost(event, [editorRef?.current, barRef.current]))
        return;
      const { target } = event;
      if (!(target instanceof HTMLElement)) return;
      const isInBar = barRef.current?.contains(target) === true;
      if (!isInBar && !editorRef?.current?.contains(target)) return;
      // Host content in the bar (a search box, a name field) keeps its own
      // keys. The bar's own pickers are buttons, never text entry.
      if (isInBar && isFocusInInputLike(target, null)) return;
      const action = shortcutAction(event);
      if (action === undefined) return;
      event.preventDefault();
      event.stopPropagation();
      event.stopImmediatePropagation();
      if (readOnly) refuseReadOnlyKey(event, readOnly.onEditAttempt);
      else onFormat?.(action);
    };
    document.addEventListener("keydown", handleKeyDown, true);
    return () => document.removeEventListener("keydown", handleKeyDown, true);
  }, [barRef, editorRef, isEnabled, onFormat, readOnly]);
};
