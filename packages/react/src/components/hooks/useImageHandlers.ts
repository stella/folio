import { useCallback, useState } from "react";

import type { EditorView } from "prosemirror-view";

import {
  applyImagePosition,
  applyImageProperties,
  applyImageTransform,
  applyImageWrapType,
  insertImageFromFile,
} from "@stll/folio-core/prosemirror/commands/image";
import type { ImageTransformAction } from "@stll/folio-core/prosemirror/commands/image";
import {
  type DocumentEditOutcome,
  refuseWithoutEditor,
} from "@stll/folio-core/prosemirror/documentEdit";
import { refuseLostPicture } from "@stll/folio-core/prosemirror/imageCommit";
import { DOCUMENT_EDIT_KIND } from "@stll/folio-core/types/documentEditKind";

import type { ImagePositionData } from "../dialogs/ImagePositionDialog";
import type { ImagePropertiesData } from "../dialogs/ImagePropertiesDialog";

// ============================================================================
// TYPES
// ============================================================================

export type ImageContext = {
  pos: number;
  wrapType: string;
  displayMode: string;
  cssFloat: string | null;
  transform: string | null;
  alt: string | null;
  borderWidth: number | null;
  borderColor: string | null;
  borderStyle: string | null;
};

export type UseImageHandlersDeps = {
  /** Returns the currently active ProseMirror editor view */
  getActiveEditorView: () => EditorView | null | undefined;
  /** Focuses the currently active editor */
  focusActiveEditor: () => void;
  /** Image context when cursor is on an image node */
  pmImageContext: ImageContext | null;
  /** Receives a picked image file that could not be read */
  onError: ((error: Error) => void) | undefined;
};

export type UseImageHandlersReturn = {
  /** Whether the image position dialog is open */
  imagePositionOpen: boolean;
  /** Set image position dialog open state */
  setImagePositionOpen: (open: boolean) => void;
  /** Whether the image properties dialog is open */
  imagePropsOpen: boolean;
  /** Set image properties dialog open state */
  setImagePropsOpen: (open: boolean) => void;
  /** Handle file input change for image insert */
  handleImageFileChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  /** Handle image wrap type change */
  handleImageWrapType: (wrapType: string) => void;
  /** Handle image transform (rotate/flip) */
  handleImageTransform: (action: ImageTransformAction) => void;
  /** Apply image position changes; the dialog closes unless it was refused */
  handleApplyImagePosition: (data: ImagePositionData) => DocumentEditOutcome;
  /** Open image properties dialog */
  handleOpenImageProperties: () => void;
  /** Apply image properties (alt text + border); the dialog closes unless it was refused */
  handleApplyImageProperties: (
    data: ImagePropertiesData,
  ) => DocumentEditOutcome;
};

// ============================================================================
// HOOK
// ============================================================================

export const useImageHandlers = ({
  getActiveEditorView,
  focusActiveEditor,
  pmImageContext,
  onError,
}: UseImageHandlersDeps): UseImageHandlersReturn => {
  // Image position dialog state
  const [imagePositionOpen, setImagePositionOpen] = useState(false);
  // Image properties dialog state
  const [imagePropsOpen, setImagePropsOpen] = useState(false);

  // Handle file selection for image insert
  const handleImageFileChange = useCallback(
    (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      if (!file) {
        return;
      }

      const view = getActiveEditorView();
      if (!view) {
        return;
      }

      void insertImageFromFile(view, file, focusActiveEditor).then((inserted) =>
        inserted.tapError((error) => onError?.(error)),
      );

      // Reset the input so the same file can be selected again
      e.target.value = "";
    },
    [getActiveEditorView, focusActiveEditor, onError],
  );

  const handleImageWrapType = useCallback(
    (wrapType: string) => {
      const view = getActiveEditorView();
      if (!view || !pmImageContext) {
        return;
      }
      if (
        applyImageWrapType(view, pmImageContext.pos, wrapType).type ===
        "applied"
      ) {
        focusActiveEditor();
      }
    },
    [getActiveEditorView, focusActiveEditor, pmImageContext],
  );

  const handleImageTransform = useCallback(
    (action: ImageTransformAction) => {
      const view = getActiveEditorView();
      if (!view || !pmImageContext) {
        return;
      }
      if (
        applyImageTransform(view, pmImageContext.pos, action).type === "applied"
      ) {
        focusActiveEditor();
      }
    },
    [getActiveEditorView, focusActiveEditor, pmImageContext],
  );

  const handleApplyImagePosition = useCallback(
    (data: ImagePositionData) => {
      const view = getActiveEditorView();
      if (!view) return refuseWithoutEditor(DOCUMENT_EDIT_KIND.pictureLayout);
      if (!pmImageContext)
        return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);
      const outcome = applyImagePosition(view, pmImageContext.pos, data);
      if (outcome.type === "applied") focusActiveEditor();
      return outcome;
    },
    [getActiveEditorView, focusActiveEditor, pmImageContext],
  );

  // Open image properties dialog
  const handleOpenImageProperties = useCallback(() => {
    setImagePropsOpen(true);
  }, []);

  const handleApplyImageProperties = useCallback(
    (data: ImagePropertiesData) => {
      const view = getActiveEditorView();
      if (!view)
        return refuseWithoutEditor(DOCUMENT_EDIT_KIND.pictureProperties);
      if (!pmImageContext)
        return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureProperties);
      const outcome = applyImageProperties(view, pmImageContext.pos, data);
      if (outcome.type === "applied") focusActiveEditor();
      return outcome;
    },
    [getActiveEditorView, focusActiveEditor, pmImageContext],
  );

  return {
    imagePositionOpen,
    setImagePositionOpen,
    imagePropsOpen,
    setImagePropsOpen,
    handleImageFileChange,
    handleImageWrapType,
    handleImageTransform,
    handleApplyImagePosition,
    handleOpenImageProperties,
    handleApplyImageProperties,
  };
};
