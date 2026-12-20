import { useCallback, useState } from "react";

import { panic } from "better-result";
import type { EditorView } from "prosemirror-view";
import { useTranslations } from "use-intl";

import {
  editHyperlinkAtCursor,
  removeHyperlinkAtCursor,
} from "@stll/folio-core/prosemirror/commands/hyperlink";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import {
  anchorTargetAttrs,
  sanitizeExternalUrl,
  windowFeaturesFor,
} from "@stll/folio-core/utils/urlSecurity";

import { toast } from "../toast";
import type { HyperlinkPopupData } from "../ui/HyperlinkPopup";

// ============================================================================
// TYPES
// ============================================================================

export type UseHyperlinkHandlersDeps = {
  /** Returns the currently active ProseMirror editor view */
  getActiveEditorView: () => EditorView | null | undefined;
  /** Focuses the currently active editor */
  focusActiveEditor: () => void;
};

export type UseHyperlinkHandlersReturn = {
  /** Popup state (Google Docs-style floating popup on link click) */
  hyperlinkPopupData: HyperlinkPopupData | null;
  /** Update popup state directly */
  setHyperlinkPopupData: (data: HyperlinkPopupData | null) => void;
  /** Handle hyperlink click to show popup */
  handleHyperlinkClick: (data: HyperlinkPopupData) => void;
  /** Navigate to the link URL in a new tab */
  handleHyperlinkPopupNavigate: (href: string) => void;
  /** Copy the link URL to clipboard */
  handleHyperlinkPopupCopy: (href: string) => void;
  /** Edit the hyperlink text and URL inline */
  handleHyperlinkPopupEdit: (displayText: string, href: string) => void;
  /** Remove the hyperlink mark from the popup */
  handleHyperlinkPopupRemove: () => void;
  /** Close the hyperlink popup */
  handleHyperlinkPopupClose: () => void;
};

// ============================================================================
// HOOK
// ============================================================================

export const useHyperlinkHandlers = ({
  getActiveEditorView,
  focusActiveEditor,
}: UseHyperlinkHandlersDeps): UseHyperlinkHandlersReturn => {
  const t = useTranslations("folio");
  const [hyperlinkPopupData, setHyperlinkPopupData] =
    useState<HyperlinkPopupData | null>(null);

  // A refused edit keeps the popup open: the editor has told the user why.
  const closeOnApplied = useCallback(
    (outcome: DocumentEditOutcome): boolean => {
      switch (outcome.type) {
        case "applied":
          setHyperlinkPopupData(null);
          focusActiveEditor();
          return true;
        case "unchanged":
        case "refused":
          return false;
        default:
          outcome satisfies never;
          return panic("Unhandled link edit outcome");
      }
    },
    [focusActiveEditor],
  );

  // Handle hyperlink click — show popup
  const handleHyperlinkClick = useCallback(
    (data: HyperlinkPopupData) => setHyperlinkPopupData(data),
    [],
  );

  const handleHyperlinkPopupNavigate = useCallback((href: string) => {
    const safeHref = sanitizeExternalUrl(href);
    if (safeHref) {
      const anchor = anchorTargetAttrs(undefined);
      window.open(safeHref, anchor.target, windowFeaturesFor(anchor));
    }
  }, []);

  const handleHyperlinkPopupCopy = useCallback((href: string) => {
    void navigator.clipboard.writeText(href);
  }, []);

  const handleHyperlinkPopupEdit = useCallback(
    (displayText: string, href: string) => {
      const view = getActiveEditorView();
      if (!view) {
        return;
      }
      closeOnApplied(editHyperlinkAtCursor(view, { displayText, href }));
    },
    [getActiveEditorView, closeOnApplied],
  );

  const handleHyperlinkPopupRemove = useCallback(() => {
    const view = getActiveEditorView();
    if (!view) {
      return;
    }

    if (
      closeOnApplied(
        removeHyperlinkAtCursor(view, { popupHref: hyperlinkPopupData?.href }),
      )
    )
      toast(t("editor.linkRemoved"));
  }, [getActiveEditorView, closeOnApplied, hyperlinkPopupData, t]);

  const handleHyperlinkPopupClose = useCallback(() => {
    setHyperlinkPopupData(null);
  }, []);

  return {
    hyperlinkPopupData,
    setHyperlinkPopupData,
    handleHyperlinkClick,
    handleHyperlinkPopupNavigate,
    handleHyperlinkPopupCopy,
    handleHyperlinkPopupEdit,
    handleHyperlinkPopupRemove,
    handleHyperlinkPopupClose,
  };
};
