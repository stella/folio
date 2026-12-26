/**
 * Hyperlink composable — owns the popup data ref and the submit /
 * remove handlers wired into the HyperlinkDialog plus the inline
 * HyperlinkPopup navigate / edit / remove actions.
 *
 * The popup edit / remove actions run the core `editHyperlinkAtCursor` /
 * `removeHyperlinkAtCursor`, which find the link run and run the editor's own
 * hyperlink command over it through the view's command owner.
 */

import { panic } from "better-result";
import type { EditorView } from "prosemirror-view";
import { type Ref, ref } from "vue";

import {
  editHyperlinkAtCursor,
  removeHyperlinkAtCursor,
} from "@stll/folio-core/prosemirror/commands/hyperlink";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import type { FolioCommandMap } from "@stll/folio-core/prosemirror/extensions/types";
import {
  anchorTargetAttrs,
  sanitizeExternalUrl,
  windowFeaturesFor,
} from "@stll/folio-core/utils/urlSecurity";

import type { HyperlinkPopupData } from "../components/ui/hyperlinkPopupTypes";

export type { HyperlinkPopupData };

export type UseHyperlinkManagementOptions = {
  editorView: Ref<EditorView | null>;
  getCommands: () => FolioCommandMap;
  /** Tell the user the popup removed a link. */
  onLinkRemoved: () => void;
};

export type HyperlinkSubmitData = {
  url?: string;
  bookmark?: string;
  displayText: string;
  /** Absent keeps the link's own; "" takes it off. */
  tooltip?: string | undefined;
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
          factory(data.displayText, href, data.tooltip),
        );
      }
    } else {
      const factory = cmds["setHyperlink"];
      if (factory) {
        executeEditorCommand(view, factory(href, data.tooltip));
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

  // A link that reads as asked closes the popup, whether this edit changed it
  // or it already did. A refused edit keeps it open with what was typed: the
  // editor has told the user why. Returns whether the edit changed the document.
  function closeUnlessRefused(
    view: EditorView,
    outcome: DocumentEditOutcome,
  ): boolean {
    switch (outcome.type) {
      case "applied":
      case "unchanged":
        hyperlinkPopupData.value = null;
        view.focus();
        return outcome.type === "applied";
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
    closeUnlessRefused(
      view,
      editHyperlinkAtCursor(view, {
        displayText,
        href,
        popupHref: hyperlinkPopupData.value?.href,
        commands: opts.getCommands(),
      }),
    );
  }

  function handleHyperlinkPopupRemove() {
    const view = opts.editorView.value;
    if (!view) return;
    const outcome = removeHyperlinkAtCursor(view, {
      popupHref: hyperlinkPopupData.value?.href,
      commands: opts.getCommands(),
    });
    if (closeUnlessRefused(view, outcome)) opts.onLinkRemoved();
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
