/**
 * Hyperlink composable — owns the popup data ref and the submit /
 * remove handlers wired into the HyperlinkDialog plus the inline
 * HyperlinkPopup navigate / edit / remove actions.
 *
 * The popup edit / remove actions route through our fork's
 * `editHyperlinkAtCursor` / `removeHyperlinkAtCursor` core commands
 * (which own the contiguous-range lookup + transaction), replacing the
 * upstream's `findHyperlinkRangeAt` + hand-built transaction (that helper
 * does not exist in our core).
 */

import { panic } from "better-result";
import type { Command } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { type Ref, ref } from "vue";

import {
  editHyperlinkAtCursor,
  removeHyperlinkAtCursor,
} from "@stll/folio-core/prosemirror/commands/hyperlink";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import {
  anchorTargetAttrs,
  sanitizeExternalUrl,
  windowFeaturesFor,
} from "@stll/folio-core/utils/urlSecurity";

import type { HyperlinkPopupData } from "../components/ui/hyperlinkPopupTypes";

export type { HyperlinkPopupData };

type CommandFactory = (...args: readonly unknown[]) => Command;

export type UseHyperlinkManagementOptions = {
  editorView: Ref<EditorView | null>;
  getCommands: () => Record<string, CommandFactory>;
  /** Tell the user the popup removed a link. */
  onLinkRemoved: () => void;
};

export type HyperlinkSubmitData = {
  url?: string;
  bookmark?: string;
  displayText: string;
  tooltip: string;
};

export function useHyperlinkManagement(opts: UseHyperlinkManagementOptions) {
  const hyperlinkPopupData = ref<HyperlinkPopupData | null>(null);

  function handleHyperlinkSubmit(data: HyperlinkSubmitData) {
    const view = opts.editorView.value;
    if (!view) return;
    const cmds = opts.getCommands();
    const { empty } = view.state.selection;
    const href = data.bookmark ? `#${data.bookmark}` : data.url;
    if (!href) return;

    if (empty && data.displayText) {
      const factory = cmds["insertHyperlink"];
      if (factory) {
        executeEditorCommand(
          view,
          factory(data.displayText, href, data.tooltip || undefined),
        );
      }
    } else {
      const factory = cmds["setHyperlink"];
      if (factory) {
        executeEditorCommand(view, factory(href, data.tooltip || undefined));
      }
    }
    view.focus();
  }

  function handleHyperlinkRemove() {
    const view = opts.editorView.value;
    if (!view) return;
    const factory = opts.getCommands()["removeHyperlink"];
    if (factory) {
      executeEditorCommand(view, factory());
    }
    view.focus();
  }

  function handleHyperlinkPopupNavigate(href: string) {
    const safeHref = sanitizeExternalUrl(href);
    if (!safeHref) return;
    const anchor = anchorTargetAttrs(undefined);
    window.open(safeHref, anchor.target, windowFeaturesFor(anchor));
    hyperlinkPopupData.value = null;
  }

  // A refused edit keeps the popup open: the editor has told the user why.
  function closeOnApplied(
    view: EditorView,
    outcome: DocumentEditOutcome,
  ): boolean {
    switch (outcome.type) {
      case "applied":
        hyperlinkPopupData.value = null;
        view.focus();
        return true;
      case "unchanged":
      case "refused":
        return false;
      default:
        outcome satisfies never;
        return panic("Unhandled link edit outcome");
    }
  }

  function handleHyperlinkPopupEdit(displayText: string, href: string) {
    const view = opts.editorView.value;
    if (!view) return;
    closeOnApplied(view, editHyperlinkAtCursor(view, { displayText, href }));
  }

  function handleHyperlinkPopupRemove() {
    const view = opts.editorView.value;
    if (!view) return;
    const outcome = removeHyperlinkAtCursor(view, {
      popupHref: hyperlinkPopupData.value?.href,
    });
    if (closeOnApplied(view, outcome)) opts.onLinkRemoved();
  }

  return {
    hyperlinkPopupData,
    handleHyperlinkSubmit,
    handleHyperlinkRemove,
    handleHyperlinkPopupNavigate,
    handleHyperlinkPopupEdit,
    handleHyperlinkPopupRemove,
  };
}
