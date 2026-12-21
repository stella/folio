/**
 * Right-click menu composable — owns the `contextMenu` /
 * `imageContextMenu` state plus the trio of handlers that surface them
 * (`handleContextMenu`, `handleSelectedImageContextMenu`,
 * `handleContextMenuAction`) and the wrap-select bridge used by the
 * image menu. Reads `selectedImage` from `useImageActions` and writes
 * back into it for cut/delete-image actions. Pages-level selection
 * primitives (`clearOverlay`, `setPmSelection`, `resolvePos`) are
 * passed in as callbacks so this composable can live independently of
 * the still-in-parent pointer wiring.
 */

import type { Node as PMNode } from "prosemirror-model";
import { type Command, NodeSelection, TextSelection } from "prosemirror-state";
import type { EditorView } from "prosemirror-view";
import {
  computed,
  type ComputedRef,
  type Ref,
  ref,
  type ShallowRef,
  watch,
} from "vue";

import { captureMenuTarget } from "@stll/folio-core/controller/hostActions";
import type { WrapType } from "@stll/folio-core/docx/wrapTypes";
import {
  findImageElement,
  type ImageLayoutTarget,
} from "@stll/folio-core/layout-painter/imageLayout";
import { visibleCustomContextMenuItems } from "@stll/folio-core/managers/customContextMenuItems";
import {
  type ListNumberingMenuState,
  listNumberingMenuState,
  NO_LIST_NUMBERING_MENU,
} from "@stll/folio-core/prosemirror";
import { applyImageWrapType } from "@stll/folio-core/prosemirror/commands/image";
import {
  buildPlainTextSlice,
  pastePlainTextSlice,
} from "@stll/folio-core/prosemirror/commands/pastePlainText";
import { replaceRangeText } from "@stll/folio-core/prosemirror/commands/replaceRangeText";
import { executeEditorCommand } from "@stll/folio-core/prosemirror/executeEditorCommand";
import { getTableContext } from "@stll/folio-core/prosemirror/extensions/nodes/TableExtension";
import { readPaintedStart } from "@stll/folio-core/utils/paintedPositions";

import type { DocxEditorProps } from "../components/DocxEditor/types";
import type {
  ImageContextMenuState,
  ImageContextMenuTextAction,
} from "../components/imageContextMenuTypes";
import {
  type ImageSelectionInfo,
  imageSelectionInfo,
} from "../components/imageSelectionTypes";
import { useTranslation } from "../i18n";
import {
  copyImageToClipboard,
  pasteClipboardContent,
  readClipboardContent,
  triggerReplaceImage,
} from "../utils/imageClipboard";

type CommandFactory = (...args: readonly unknown[]) => Command;

type CssFloat = "left" | "right" | "none" | null;

const WRAP_TYPE_SET: ReadonlySet<string> = new Set<WrapType>([
  "inline",
  "square",
  "tight",
  "through",
  "topAndBottom",
  "behind",
  "inFront",
]);

function isWrapTypeValue(value: unknown): value is WrapType {
  return typeof value === "string" && WRAP_TYPE_SET.has(value);
}

function readWrapType(value: unknown): WrapType {
  return isWrapTypeValue(value) ? value : "inline";
}

function readCssFloat(value: unknown): CssFloat {
  return value === "left" || value === "right" || value === "none"
    ? value
    : null;
}

export type TextContextMenuState = {
  isOpen: boolean;
  position: { x: number; y: number };
  hasSelection: boolean;
  inTable: boolean;
  onImage: boolean;
  canMergeCells: boolean;
  canSplitCell: boolean;
  /** Restart / continue / set-value entries for the list item under the caret. */
  listNumbering: ListNumberingMenuState;
};

export type CustomContextMenuItem = NonNullable<
  DocxEditorProps["customContextMenuItems"]
>[number];

export type UseContextMenusOptions = {
  onContextMenuRequest?: DocxEditorProps["onContextMenuRequest"];
  getActiveStory?: () => "body" | "headerFooter" | "note" | "none";
  readOnly: Readonly<Ref<boolean>>;
  editorView: Ref<EditorView | null>;
  selectedImage: ShallowRef<ImageSelectionInfo | null>;
  showImageProperties: Ref<boolean>;
  /** Opens the Set Numbering Value dialog. */
  showNumberingValue: Ref<boolean>;
  getCommands: () => Record<string, CommandFactory>;
  clearOverlay: () => void;
  /** Receives a failure the user's action could not complete, such as an unreadable image file. */
  reportError: (error: Error) => void;
  setPmSelection: (anchor: number, head?: number) => void;
  resolvePos: (clientX: number, clientY: number) => number | null;
  /** Host-injected menu entries that lead the menu. */
  customContextMenuItems?: () => readonly CustomContextMenuItem[] | undefined;
  /**
   * Fires with the item id (menu-namespace stripped) and the selection range
   * captured when the menu opened. Right-click can collapse the live PM
   * selection, so the captured range is preferred when non-empty.
   */
  onCustomContextAction?: (
    id: string,
    selectionRange: { from: number; to: number },
  ) => void;
  onCopy?: () => void;
  onCut?: () => void;
  onPaste?: () => void;
  /** The clipboard could not be read for a paste from the menu. */
  onClipboardReadFailed: () => void;
};

export type UseContextMenusReturn = {
  contextMenu: Ref<TextContextMenuState>;
  imageContextMenu: Ref<ImageContextMenuState | null>;
  imageContextMenuTextActions: ComputedRef<ImageContextMenuTextAction[]>;
  /** Host items authorized for the current text menu. */
  customTextMenuItems: ComputedRef<CustomContextMenuItem[]>;
  handleContextMenu: (event: MouseEvent) => void;
  handleSelectedImageContextMenu: (event: MouseEvent) => void;
  handleImageWrapSelect: (target: ImageLayoutTarget) => void;
  handleContextMenuAction: (action: string) => void;
};

export function useContextMenus(
  opts: UseContextMenusOptions,
): UseContextMenusReturn {
  const { t } = useTranslation();

  const contextMenu = ref<TextContextMenuState>({
    isOpen: false,
    position: { x: 0, y: 0 },
    hasSelection: false,
    inTable: false,
    onImage: false,
    canMergeCells: false,
    canSplitCell: false,
    listNumbering: NO_LIST_NUMBERING_MENU,
  });

  // Image-specific right-click menu — shows wrap-mode options instead of the
  // generic text menu when the user right-clicks a rendered image.
  const imageContextMenu = ref<ImageContextMenuState | null>(null);

  // Selection range captured when the text menu opens. Right-click can collapse
  // the live PM selection, so `custom:` actions resolve against this snapshot
  // (preferring it when non-empty) rather than the post-click selection.
  const capturedSelectionRange = ref<{ from: number; to: number }>({
    from: 0,
    to: 0,
  });

  let menuTarget: ReturnType<typeof captureMenuTarget> | undefined;
  watch(
    () => contextMenu.value.isOpen,
    (open) => {
      if (!open) menuTarget = undefined;
    },
    { flush: "sync" },
  );

  const customTextMenuItems = computed(() =>
    visibleCustomContextMenuItems(opts.customContextMenuItems?.(), {
      isOpen: contextMenu.value.isOpen,
      hasSelection: contextMenu.value.hasSelection,
      readOnly: opts.readOnly.value,
      selectionRange: capturedSelectionRange.value,
    }),
  );

  // Cut / Copy / Paste / Delete items appended below the layout choices in
  // the image context menu so users don't have to flip menus to do
  // clipboard work on a selected image.
  const imageContextMenuTextActions = computed<ImageContextMenuTextAction[]>(
    () => [
      {
        action: "cut",
        label: t("contextMenu.cut"),
        shortcut: t("contextMenu.cutShortcut"),
      },
      {
        action: "copy",
        label: t("contextMenu.copy"),
        shortcut: t("contextMenu.copyShortcut"),
      },
      {
        action: "paste",
        label: t("contextMenu.paste"),
        shortcut: t("contextMenu.pasteShortcut"),
        dividerAfter: true,
      },
      {
        action: "delete",
        label: t("contextMenu.delete"),
        shortcut: t("contextMenu.deleteShortcut"),
      },
    ],
  );

  function runCommand(view: EditorView, command: Command): void {
    executeEditorCommand(view, command);
  }

  function buildImageMenuState(
    node: PMNode,
    pmPos: number,
    position: { x: number; y: number },
  ): ImageContextMenuState {
    return {
      open: true,
      position,
      pmPos,
      currentWrapType: readWrapType(node.attrs["wrapType"]),
      currentCssFloat: readCssFloat(node.attrs["cssFloat"]),
    };
  }

  function handleContextMenu(event: MouseEvent) {
    const view = opts.editorView.value;
    if (!view) return;

    // Check if right-click is on an image
    const imageEl = findImageElement(event.target);
    if (imageEl) {
      const pmStart = readPaintedStart(imageEl) ?? Number.NaN;
      if (!Number.isNaN(pmStart)) {
        try {
          const sel = NodeSelection.create(view.state.doc, pmStart);
          view.dispatch(view.state.tr.setSelection(sel));
        } catch {
          /* ignore */
        }
        opts.selectedImage.value = imageSelectionInfo(view, {
          element: imageEl,
          pmPos: pmStart,
        });
        opts.clearOverlay();

        // Image right-click takes priority over the text context menu —
        // surface the layout-options menu instead and bail out.
        const node = view.state.doc.nodeAt(pmStart);
        if (node && node.type.name === "image") {
          imageContextMenu.value = buildImageMenuState(node, pmStart, {
            x: event.clientX,
            y: event.clientY,
          });
          contextMenu.value.isOpen = false;
          return;
        }
      }
    }

    // Move the PM caret to the right-click point unless the click landed
    // inside the current selection (or exactly on a collapsed caret —
    // re-dispatching the same position would force a needless re-layout).
    // Mirrors React's PagedEditor: table ops and other caret-scoped
    // actions then operate on the cell/run the user actually clicked.
    const clickPos = opts.resolvePos(event.clientX, event.clientY);
    {
      const { from, to } = view.state.selection;
      if (clickPos !== null && (clickPos < from || clickPos > to)) {
        try {
          opts.setPmSelection(clickPos);
        } catch {
          // resolved position may be out of range after a concurrent edit
        }
      }
    }

    const { empty, from, to } = view.state.selection;
    const story = opts.getActiveStory?.() ?? "body";
    const target = captureMenuTarget(view, story);
    if (
      opts.onContextMenuRequest?.({
        x: event.clientX,
        y: event.clientY,
        position: clickPos,
        story,
        readOnly: opts.readOnly.value,
        selection:
          !empty && view.state.selection instanceof TextSelection
            ? { from, to }
            : null,
      }) === "handled"
    ) {
      contextMenu.value.isOpen = false;
      imageContextMenu.value = null;
      return;
    }
    const tableCtx = getTableContext(view.state);

    // Snapshot the (post-caret-move) selection so a host `custom:` action can
    // recover the range even if the click collapsed it.
    menuTarget = target;
    capturedSelectionRange.value = { from, to };

    // Right-clicking outside an image clears any open image context menu
    // — otherwise the image menu can stay visible while TextContextMenu
    // is shown over a different element. Mirrors React's PagedEditor
    // exclusivity (only one of the two menus visible at a time).
    if (imageContextMenu.value) imageContextMenu.value = null;

    contextMenu.value = {
      isOpen: true,
      position: { x: event.clientX, y: event.clientY },
      hasSelection: !empty,
      inTable: tableCtx.isInTable,
      onImage: !!imageEl,
      canMergeCells: !!tableCtx.hasMultiCellSelection,
      canSplitCell: !!tableCtx.canSplitCell,
      listNumbering: listNumberingMenuState(view.state),
    };
  }

  function handleSelectedImageContextMenu(event: MouseEvent) {
    const view = opts.editorView.value;
    const sel = opts.selectedImage.value;
    if (!view || !sel) return;
    const node = view.state.doc.nodeAt(sel.pmPos);
    if (!node || node.type.name !== "image") return;
    imageContextMenu.value = buildImageMenuState(node, sel.pmPos, {
      x: event.clientX,
      y: event.clientY,
    });
    contextMenu.value.isOpen = false;
  }

  function handleImageWrapSelect(target: ImageLayoutTarget) {
    const view = opts.editorView.value;
    const state = imageContextMenu.value;
    if (!view || !state) return;
    if (applyImageWrapType(view, state.pmPos, target).type === "applied")
      view.focus();
  }

  function handleContextMenuAction(action: string) {
    const view = opts.editorView.value;
    if (!view) return;
    const cmds = opts.getCommands();

    // Host-injected entries carry a `custom:` namespace. Resolve the range from
    // the captured snapshot (preferred when non-empty), otherwise the live
    // selection — mirrors React's DocxEditor `custom:` branch.
    if (action.startsWith("custom:")) {
      const id = action.slice("custom:".length);
      if (
        !menuTarget?.(view, opts.getActiveStory?.() ?? "body") ||
        !customTextMenuItems.value.some((item) => item.id === id)
      )
        return;
      const captured = capturedSelectionRange.value;
      const range =
        captured.from !== captured.to
          ? captured
          : { from: view.state.selection.from, to: view.state.selection.to };
      opts.onCustomContextAction?.(id, range);
      view.focus();
      return;
    }

    switch (action) {
      case "cut":
        if (opts.selectedImage.value) {
          const pos = opts.selectedImage.value.pmPos;
          copyImageToClipboard(view, pos);
          const node = view.state.doc.nodeAt(pos);
          if (
            node &&
            executeEditorCommand(
              view,
              replaceRangeText({
                from: pos,
                to: pos + node.nodeSize,
                text: "",
              }),
            )
          ) {
            opts.selectedImage.value = null;
            opts.onCut?.();
          }
        } else {
          // Focus the hidden PM first so the browser's clipboard op targets it.
          // The hidden editor is off-screen (left: -9999px) and not focused
          // after a context-menu click, so execCommand would otherwise no-op
          // (#929). The trailing view.focus() below runs too late.
          view.focus();
          document.execCommand("cut");
        }
        break;
      case "copy":
        if (opts.selectedImage.value) {
          copyImageToClipboard(view, opts.selectedImage.value.pmPos);
          opts.onCopy?.();
        } else {
          view.focus();
          document.execCommand("copy");
        }
        break;
      case "paste":
        // Only a failed read is reported here; a failed paste propagates.
        void readClipboardContent().then((content) => {
          // The read is async: the editor may have gone while it ran.
          if (
            !view.isDestroyed &&
            pasteClipboardContent(view, content).type === "applied"
          )
            opts.onPaste?.();
          return undefined;
        }, opts.onClipboardReadFailed);
        break;
      case "pasteAsPlainText":
        // Strip all formatting — insert the clipboard's text/plain only.
        void navigator.clipboard.readText().then((text) => {
          // The read is async: the editor may have gone while it ran.
          if (
            text &&
            !view.isDestroyed &&
            pastePlainTextSlice(
              view,
              buildPlainTextSlice(text, view.state.schema),
            ).type === "applied"
          )
            opts.onPaste?.();
          return undefined;
        }, opts.onClipboardReadFailed);
        break;
      case "delete": {
        const { from, to } = view.state.selection;
        if (from !== to)
          executeEditorCommand(view, replaceRangeText({ from, to, text: "" }));
        break;
      }
      case "selectAll": {
        const sel = TextSelection.create(
          view.state.doc,
          0,
          view.state.doc.content.size,
        );
        view.dispatch(view.state.tr.setSelection(sel));
        break;
      }
      case "imageProperties":
        if (opts.selectedImage.value) {
          opts.showImageProperties.value = true;
        }
        break;
      case "replaceImage":
        if (opts.selectedImage.value) {
          triggerReplaceImage(
            view,
            opts.selectedImage.value.pmPos,
            opts.reportError,
          );
        }
        break;
      case "deleteImage": {
        if (opts.selectedImage.value) {
          const pos = opts.selectedImage.value.pmPos;
          const node = view.state.doc.nodeAt(pos);
          if (
            node &&
            executeEditorCommand(
              view,
              replaceRangeText({
                from: pos,
                to: pos + node.nodeSize,
                text: "",
              }),
            )
          )
            opts.selectedImage.value = null;
        }
        break;
      }
      case "addRowAbove":
      case "addRowBelow":
      case "deleteRow":
      case "addColumnLeft":
      case "addColumnRight":
      case "deleteColumn":
      case "mergeCells":
      case "splitCell":
      case "selectTable":
      case "deleteTable":
      case "restartNumbering":
      case "continueNumbering": {
        const factory = cmds[action];
        if (factory) runCommand(view, factory());
        break;
      }
      case "setNumberingValue":
        opts.showNumberingValue.value = true;
        break;
    }
    view.focus();
  }

  return {
    contextMenu,
    imageContextMenu,
    imageContextMenuTextActions,
    customTextMenuItems,
    handleContextMenu,
    handleSelectedImageContextMenu,
    handleImageWrapSelect,
    handleContextMenuAction,
  };
}
