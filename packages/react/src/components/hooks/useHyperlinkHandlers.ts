import { useCallback, useMemo, useState } from "react";

import { panic } from "better-result";
import type { Node as PMNode } from "prosemirror-model";
import type { Selection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import { useTranslations } from "use-intl";

import {
  editHyperlinkAtCursor,
  insertHyperlinkAtSelection,
  linkAtCursor,
  removeHyperlinkAtCursor,
} from "@stll/folio-core/prosemirror/commands/hyperlink";
import type { DocumentEditOutcome } from "@stll/folio-core/prosemirror/documentEdit";
import type { FolioCommandMap } from "@stll/folio-core/prosemirror/extensions/types";
import { canonicalRefusalNotice } from "@stll/folio-core/types/canonicalCapabilities";
import {
  anchorTargetAttrs,
  sanitizeExternalUrl,
  windowFeaturesFor,
} from "@stll/folio-core/utils/urlSecurity";

import type {
  HyperlinkDialogProps,
  HyperlinkDialogRefusal,
} from "../dialogs/HyperlinkDialog";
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
  /** The editor's command registry, whose hyperlink commands edit links */
  getCommands: () => FolioCommandMap;
};

/** The open link dialog: a new link, or the one the cursor is in. */
export type LinkDialogMount = Omit<HyperlinkDialogProps, "isOpen">;

export type UseHyperlinkHandlersReturn = {
  /** Open the dialog for the selection, or for the link at the cursor */
  openLinkDialog: () => void;
  linkDialog: LinkDialogMount | null;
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

/** What the dialog was opened on. Its positions hold in this document only. */
type LinkTarget = { view: EditorView; doc: PMNode; selection: Selection } & (
  | { type: "new"; selectedText: string }
  | {
      type: "existing";
      link: { displayText: string; href: string; tooltip: string };
    }
);

export const useHyperlinkHandlers = ({
  getActiveEditorView,
  focusActiveEditor,
  getCommands,
}: UseHyperlinkHandlersDeps): UseHyperlinkHandlersReturn => {
  const t = useTranslations("folio");
  const [hyperlinkPopupData, setHyperlinkPopupData] =
    useState<HyperlinkPopupData | null>(null);

  // A link that reads as asked closes the popup, whether this edit changed it
  // or it already did. A refused edit keeps it open: the editor has told the
  // user why. Returns whether the edit changed the document.
  const closeUnlessRefused = useCallback(
    (outcome: DocumentEditOutcome): boolean => {
      switch (outcome.type) {
        case "applied":
        case "unchanged":
          setHyperlinkPopupData(null);
          focusActiveEditor();
          return outcome.type === "applied";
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
      closeUnlessRefused(
        editHyperlinkAtCursor(view, {
          displayText,
          href,
          popupHref: hyperlinkPopupData?.href,
          commands: getCommands(),
        }),
      );
    },
    [getActiveEditorView, closeUnlessRefused, getCommands, hyperlinkPopupData],
  );

  const handleHyperlinkPopupRemove = useCallback(() => {
    const view = getActiveEditorView();
    if (!view) {
      return;
    }

    if (
      closeUnlessRefused(
        removeHyperlinkAtCursor(view, {
          popupHref: hyperlinkPopupData?.href,
          commands: getCommands(),
        }),
      )
    )
      toast(t("editor.linkRemoved"));
  }, [
    getActiveEditorView,
    closeUnlessRefused,
    getCommands,
    hyperlinkPopupData,
    t,
  ]);

  const [linkTarget, setLinkTarget] = useState<LinkTarget | null>(null);
  const openLinkDialog = useCallback(() => {
    const view = getActiveEditorView();
    if (!view) {
      return;
    }
    const { doc, selection } = view.state;
    const link = selection.empty ? linkAtCursor(view.state) : undefined;
    const opened = { view, doc, selection };
    setLinkTarget(
      link === undefined
        ? {
            ...opened,
            type: "new",
            selectedText: doc.textBetween(selection.from, selection.to),
          }
        : { ...opened, type: "existing", link },
    );
  }, [getActiveEditorView]);
  const linkDialog = useMemo((): LinkDialogMount | null => {
    if (linkTarget === null) {
      return null;
    }
    const { view, doc, selection } = linkTarget;
    const onClose = () => setLinkTarget(null);
    // The caret may have moved since; the edit is of what the dialog shows.
    const run = (
      edit: () => DocumentEditOutcome,
    ): HyperlinkDialogRefusal | undefined => {
      if (
        getActiveEditorView() !== view ||
        view.isDestroyed ||
        view.state.doc !== doc
      ) {
        return { refused: t("dialogs.hyperlink.documentChanged") };
      }
      if (!view.state.selection.eq(selection)) {
        view.dispatch(view.state.tr.setSelection(selection));
      }
      const outcome = edit();
      if (outcome.type === "refused") {
        return {
          refused: canonicalRefusalNotice(outcome.reason, t, outcome.edit),
        };
      }
      focusActiveEditor();
      return undefined;
    };
    if (linkTarget.type === "new") {
      return {
        onClose,
        onSubmit: ({ displayText, href, tooltip }) =>
          run(() =>
            insertHyperlinkAtSelection(view, {
              commands: getCommands(),
              displayText,
              href,
              tooltip,
            }),
          ),
        selectedText: linkTarget.selectedText,
      };
    }
    const { link } = linkTarget;
    return {
      onClose,
      onSubmit: ({ displayText, href, tooltip }) =>
        run(() =>
          editHyperlinkAtCursor(view, {
            commands: getCommands(),
            // The dialog trims its text; spaces inside the link are no edit.
            displayText:
              displayText === link.displayText.trim()
                ? link.displayText
                : displayText,
            href,
            popupHref: link.href,
            tooltip: tooltip ?? "",
          }),
        ),
      onRemove: () =>
        run(() =>
          removeHyperlinkAtCursor(view, {
            commands: getCommands(),
            popupHref: link.href,
          }),
        ),
      currentData: link,
      ...(link.href.startsWith("#") && {
        bookmarks: [{ name: link.href.slice(1) }],
      }),
    };
  }, [focusActiveEditor, getActiveEditorView, getCommands, linkTarget, t]);

  const handleHyperlinkPopupClose = useCallback(() => {
    setHyperlinkPopupData(null);
  }, []);

  return {
    openLinkDialog,
    linkDialog,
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
