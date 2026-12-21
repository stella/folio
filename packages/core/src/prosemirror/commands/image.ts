/**
 * Image commands
 *
 * Framework-agnostic ProseMirror operations for editing and inserting images,
 * extracted from the React `useImageHandlers` hook. The pure helpers (wrap-mode
 * resolution, transform math, position normalization, size constraint) carry no
 * editor state; the `apply*` operations mutate the node at a known position; and
 * `insertImageFromFile` reads a file and inserts an image node.
 *
 * The adapter keeps only React glue: the dialog open/close state, the file
 * input, and refocusing the editor after each operation.
 */

import { Result, TaggedError, type TaggedErrorClass } from "better-result";
import { Fragment, Slice } from "prosemirror-model";
import type { EditorView } from "prosemirror-view";

import { FOLIO_INSERTED_PICTURE_FRAME_LOCKS } from "../../docx/graphicFrameLocks";
import { wrapPolygonFor } from "../../docx/wrapPolygon";
import {
  CANONICAL_CONDITION,
  type CanonicalRefusalGround,
} from "../../types/canonicalCapabilities";
import type { ImageTransform } from "../../types/document";
import { DOCUMENT_EDIT_KIND } from "../../types/documentEditKind";
import {
  IMAGE_HORIZONTAL_ALIGNMENT_VALUES,
  IMAGE_HORIZONTAL_RELATIVE_TO_VALUES,
  IMAGE_VERTICAL_ALIGNMENT_VALUES,
  IMAGE_VERTICAL_RELATIVE_TO_VALUES,
} from "../../types/documentEnumValues";
import { isSafeImageFile } from "../../utils/imageValidation";
import { sanitizeImageSrc } from "../../utils/sanitizeImageSrc";
import { expectImageAttrs, mergeImageAttrs } from "../attrs";
import {
  authoredTransformAttrs,
  readAuthoredTransform,
} from "../authoredTransformAttrs";
import { dispatchClipboardIntent } from "../clipboardIntent";
import {
  dispatchDocumentEdit,
  type DocumentEditOutcome,
  refuseDocumentEdit,
  refuseWithoutEditor,
} from "../documentEdit";
import { editableImageAt, refuseLostPicture } from "../imageCommit";
import type { ImageAttrs, ImagePositionAttrs } from "../schema/nodes";

// ============================================================================
// INPUT TYPES (structural mirrors of the adapter's dialog payloads)
// ============================================================================

export type ImagePositionInput = {
  horizontal?: {
    relativeTo?: string;
    posOffset?: number;
    align?: string;
  };
  vertical?: {
    relativeTo?: string;
    posOffset?: number;
    align?: string;
  };
  distTop?: number;
  distBottom?: number;
  distLeft?: number;
  distRight?: number;
};

export type ImagePropertiesInput = {
  alt?: string;
  borderWidth?: number;
  borderColor?: string;
  borderStyle?: string;
};

export type ImageTransformAction = "rotateCW" | "rotateCCW" | "flipH" | "flipV";

// ============================================================================
// PURE HELPERS
// ============================================================================

type ResolvedImageWrap = {
  wrapType: NonNullable<ImageAttrs["wrapType"]>;
  displayMode: ImageAttrs["displayMode"];
  cssFloat: ImageAttrs["cssFloat"];
};

/** Map a toolbar wrap selection to the image's wrapType/displayMode/cssFloat, or null when unknown. */
export const resolveImageWrap = (
  wrapType: string,
): ResolvedImageWrap | null => {
  switch (wrapType) {
    case "inline":
      return { wrapType: "inline", displayMode: "inline", cssFloat: undefined };
    case "square":
    case "tight":
    case "through":
      return { wrapType, displayMode: "float", cssFloat: "left" };
    case "topAndBottom":
      return {
        wrapType: "topAndBottom",
        displayMode: "block",
        cssFloat: undefined,
      };
    case "behind":
    case "inFront":
      return { wrapType, displayMode: "float", cssFloat: "none" };
    case "wrapLeft":
    case "squareRight":
      return { wrapType: "square", displayMode: "float", cssFloat: "right" };
    case "wrapRight":
    case "squareLeft":
      return { wrapType: "square", displayMode: "float", cssFloat: "left" };
    default:
      return null;
  }
};

const QUARTER_TURN = 90;
const FULL_TURN = 360;

/**
 * The turn `degrees` names, in `[0, 360)`.
 *
 * `%` keeps the sign of its left operand in JavaScript, and an authored
 * rotation may be negative, so a bare remainder answers `-270` where the
 * drawing is at `90`.
 */
const withinOneTurn = (degrees: number): number =>
  ((degrees % FULL_TURN) + FULL_TURN) % FULL_TURN;

/**
 * The authored transform after applying a rotate/flip action.
 *
 * Every field the action decides is stated: rotating back to zero states zero,
 * un-flipping states `false`. The editor is saying what the drawing is now, and
 * leaving the field absent would hand the decision back to the file.
 */
export const computeImageTransform = (
  current: ImageTransform | undefined,
  action: ImageTransformAction,
): ImageTransform => {
  const rotation = current?.rotation ?? 0;
  switch (action) {
    case "rotateCW":
      return { ...current, rotation: withinOneTurn(rotation + QUARTER_TURN) };
    case "rotateCCW":
      return { ...current, rotation: withinOneTurn(rotation - QUARTER_TURN) };
    case "flipH":
      return { ...current, flipH: current?.flipH !== true };
    case "flipV":
      return { ...current, flipV: current?.flipV !== true };
    default: {
      const exhaustive: never = action;
      return exhaustive;
    }
  }
};

const isOneOf = <T extends string>(
  value: string | undefined,
  values: readonly T[],
): value is T =>
  value !== undefined && values.some((allowed) => allowed === value);

export const normalizeImageHorizontalPosition = (
  data: ImagePositionInput["horizontal"],
): ImagePositionAttrs["horizontal"] | undefined => {
  if (!data) {
    return undefined;
  }
  if (!isOneOf(data.relativeTo, IMAGE_HORIZONTAL_RELATIVE_TO_VALUES)) {
    return undefined;
  }

  const align = isOneOf(data.align, IMAGE_HORIZONTAL_ALIGNMENT_VALUES)
    ? data.align
    : undefined;
  return {
    relativeTo: data.relativeTo,
    ...(typeof data.posOffset === "number"
      ? { posOffset: data.posOffset }
      : {}),
    ...(align ? { align } : {}),
  };
};

export const normalizeImageVerticalPosition = (
  data: ImagePositionInput["vertical"],
): ImagePositionAttrs["vertical"] | undefined => {
  if (!data) {
    return undefined;
  }
  if (!isOneOf(data.relativeTo, IMAGE_VERTICAL_RELATIVE_TO_VALUES)) {
    return undefined;
  }

  const align = isOneOf(data.align, IMAGE_VERTICAL_ALIGNMENT_VALUES)
    ? data.align
    : undefined;
  return {
    relativeTo: data.relativeTo,
    ...(typeof data.posOffset === "number"
      ? { posOffset: data.posOffset }
      : {}),
    ...(align ? { align } : {}),
  };
};

/** Clamp an image's intrinsic size to the page text width, preserving aspect ratio. */
export const constrainImageSize = (
  width: number,
  height: number,
): { width: number; height: number } => {
  const maxWidth = 612; // ~6.375 inches
  if (width <= maxWidth) {
    return { width, height };
  }

  const scale = maxWidth / width;
  return {
    width: maxWidth,
    height: Math.max(1, Math.round(height * scale)),
  };
};

// ============================================================================
// VIEW OPERATIONS
// ============================================================================

/** Change the wrap mode of the image at `pos`. */
export const applyImageWrapType = (
  view: EditorView,
  pos: number,
  wrapType: string,
): DocumentEditOutcome => {
  const node = editableImageAt(view, pos);
  if (!node) return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);

  const resolved = resolveImageWrap(wrapType);
  if (!resolved)
    return refuseDocumentEdit(view, DOCUMENT_EDIT_KIND.pictureLayout, {
      condition: CANONICAL_CONDITION.invalidRequest,
    });

  // A tight or through wrap has to state a `wp:wrapPolygon`, so becoming one
  // mints the rectangle here, once, and the drawing carries it from then on as
  // a value of its own. Minting it at the save instead would leave the editor
  // holding a wrap the document does not describe, and would re-mint over an
  // outline a later edit had given the drawing. A wrap that states no polygon
  // keeps the one it had, so a trip through another wrap mode does not erase
  // an authored outline.
  const authoredPolygon = expectImageAttrs(node).wrapPolygon;

  const tr = view.state.tr.setNodeMarkup(
    pos,
    undefined,
    mergeImageAttrs(node, {
      wrapType: resolved.wrapType,
      displayMode: resolved.displayMode,
      cssFloat: resolved.cssFloat,
      wrapPolygon:
        wrapPolygonFor(resolved.wrapType, authoredPolygon) ?? authoredPolygon,
    }),
  );
  return dispatchDocumentEdit(
    view,
    tr.scrollIntoView(),
    DOCUMENT_EDIT_KIND.pictureLayout,
  );
};

/** Rotate or flip the image at `pos`. */
export const applyImageTransform = (
  view: EditorView,
  pos: number,
  action: ImageTransformAction,
): DocumentEditOutcome => {
  const node = editableImageAt(view, pos);
  if (!node) return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);

  const transform = computeImageTransform(
    readAuthoredTransform(expectImageAttrs(node)),
    action,
  );

  const tr = view.state.tr.setNodeMarkup(
    pos,
    undefined,
    mergeImageAttrs(node, authoredTransformAttrs(transform)),
  );
  return dispatchDocumentEdit(
    view,
    tr.scrollIntoView(),
    DOCUMENT_EDIT_KIND.pictureLayout,
  );
};

/** Apply position + text-wrap distances to the image at `pos`. */
export const applyImagePosition = (
  view: EditorView,
  pos: number,
  data: ImagePositionInput,
): DocumentEditOutcome => {
  const node = editableImageAt(view, pos);
  if (!node) return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureLayout);

  const attrs = expectImageAttrs(node);
  const horizontal = normalizeImageHorizontalPosition(data.horizontal);
  const vertical = normalizeImageVerticalPosition(data.vertical);
  const tr = view.state.tr.setNodeMarkup(
    pos,
    undefined,
    mergeImageAttrs(node, {
      position:
        horizontal || vertical
          ? {
              ...(horizontal ? { horizontal } : {}),
              ...(vertical ? { vertical } : {}),
            }
          : undefined,
      distTop: data.distTop ?? attrs.distTop,
      distBottom: data.distBottom ?? attrs.distBottom,
      distLeft: data.distLeft ?? attrs.distLeft,
      distRight: data.distRight ?? attrs.distRight,
    }),
  );
  return dispatchDocumentEdit(
    view,
    tr.scrollIntoView(),
    DOCUMENT_EDIT_KIND.pictureLayout,
  );
};

/** Apply alt text + border properties to the image at `pos`. */
export const applyImageProperties = (
  view: EditorView,
  pos: number,
  data: ImagePropertiesInput,
): DocumentEditOutcome => {
  const node = editableImageAt(view, pos);
  if (!node)
    return refuseLostPicture(view, DOCUMENT_EDIT_KIND.pictureProperties);

  const tr = view.state.tr.setNodeMarkup(
    pos,
    undefined,
    mergeImageAttrs(node, {
      alt: data.alt,
      borderWidth: data.borderWidth,
      borderColor: data.borderColor,
      borderStyle: data.borderStyle,
    }),
  );
  return dispatchDocumentEdit(
    view,
    tr.scrollIntoView(),
    DOCUMENT_EDIT_KIND.pictureProperties,
  );
};

/** What became of a picked image file, or why it could not be read. */
export type ImageFileOutcome = Result<DocumentEditOutcome, ImageFileError>;

/** A picture file read, sized for the page and named after the file. */
export const readPictureFile = async (
  file: File,
): Promise<Result<InsertedPicture, ImageFileError>> => {
  const read = await readImageFile(file);
  if (read.isErr()) return Result.err(read.error);
  const { src, width, height } = read.value;
  const constrained = constrainImageSize(width, height);
  // The insert names the object it creates. The serializer names nothing:
  // a generated `wp:docPr@name` there would overwrite every authored one.
  return Result.ok({
    src,
    name: file.name,
    width: constrained.width,
    height: constrained.height,
  });
};

/**
 * Read an image file, then insert a constrained inline image node at the
 * current selection. `onInserted` runs once the image is in the document. A
 * schema with no image node refuses it, as does an editor that closed while
 * the file was read; a file that fails validation or cannot be read is the
 * error.
 */
export const insertImageFromFile = async (
  view: EditorView,
  file: File,
  onInserted: () => void,
): Promise<ImageFileOutcome> => {
  const read = await readPictureFile(file);
  if (read.isErr()) return Result.err(read.error);
  const outcome = view.isDestroyed
    ? refuseWithoutEditor(DOCUMENT_EDIT_KIND.insertPicture)
    : insertPicture(view, read.value);
  if (outcome.type === "applied") onInserted();
  return Result.ok(outcome);
};

/** A picture to insert: its source and the size it is shown at. */
export type InsertedPicture = {
  src: string;
  width: number;
  height: number;
  /** The file it came from, which names the picture and describes it. */
  name?: string;
};

/**
 * Put an inline picture in place of the selection: as a paste through the
 * session that owns the view, or with no session as an edit the gate
 * decides. A schema with no image node refuses it.
 */
export const insertPicture = (
  view: EditorView,
  { src, width, height, name }: InsertedPicture,
): DocumentEditOutcome => {
  const edit = DOCUMENT_EDIT_KIND.insertPicture;
  const imageType = view.state.schema.nodes["image"];
  if (!imageType)
    return refuseDocumentEdit(view, edit, {
      condition: CANONICAL_CONDITION.invalidRequest,
    });
  const picture = imageType.create({
    src,
    ...(name !== undefined && { docPrName: name, alt: name }),
    width,
    height,
    rId: `rId_img_${Date.now()}`,
    wrapType: "inline",
    displayMode: "inline",
    frameLocks: FOLIO_INSERTED_PICTURE_FRAME_LOCKS,
  });
  const owned = dispatchClipboardIntent(
    view,
    new Slice(Fragment.from(picture), 0, 0),
    edit,
  );
  if (owned !== undefined) return owned;
  return dispatchDocumentEdit(
    view,
    view.state.tr.replaceSelectionWith(picture).scrollIntoView(),
    edit,
  );
};

/**
 * Read an image file, then make it the picture of the image at `pos`, scaled
 * to fit the box the image had. A position that holds no image taking direct
 * edits, before or after the file is read, refuses it; a file that fails
 * validation or cannot be read is the error.
 */
export const replaceImageFromFile = async (
  view: EditorView,
  pos: number,
  file: File,
): Promise<ImageFileOutcome> => {
  if (!editableImageAt(view, pos))
    return Result.ok(
      refuseLostPicture(view, DOCUMENT_EDIT_KIND.replacePicture),
    );

  const read = await readImageFile(file);
  if (read.isErr()) {
    return read;
  }
  const { src, ...loaded } = read.value;
  const node = editableImageAt(view, pos);
  if (!node)
    return Result.ok(
      refuseLostPicture(view, DOCUMENT_EDIT_KIND.replacePicture),
    );

  const { width = loaded.width, height = loaded.height } =
    expectImageAttrs(node);
  const scale = Math.min(width / loaded.width, height / loaded.height);
  const tr = view.state.tr.setNodeMarkup(
    pos,
    undefined,
    mergeImageAttrs(node, {
      src,
      width: Math.round(loaded.width * scale),
      height: Math.round(loaded.height * scale),
      rId: `rId_img_${Date.now()}`,
    }),
  );
  return Result.ok(
    dispatchDocumentEdit(
      view,
      tr.scrollIntoView(),
      DOCUMENT_EDIT_KIND.replacePicture,
    ),
  );
};

const ImageFileErrorBase: TaggedErrorClass<"ImageFileError"> =
  TaggedError("ImageFileError");

/** A picked image file that could not be read or decoded. */
export class ImageFileError extends ImageFileErrorBase<{
  message: string;
  cause?: unknown;
}> {
  /** A file the editor cannot show asks for no change a document allows. */
  readonly ground = {
    condition: CANONICAL_CONDITION.invalidRequest,
  } as const satisfies CanonicalRefusalGround;
}

const UNSHOWN_IMAGE_MESSAGE =
  "The image file is not a picture the editor can show; choose another image file.";

type LoadedImage = { src: string; width: number; height: number };

const unreadableImageFile =
  (file: File) =>
  (cause: unknown): ImageFileError =>
    cause instanceof ImageFileError
      ? cause
      : new ImageFileError({
          message: `The image file "${file.name}" could not be read; pick it again or choose another file.`,
          cause,
        });

const readImageFile = async (
  file: File,
): Promise<Result<LoadedImage, ImageFileError>> => {
  const safe = await Result.tryPromise({
    try: () => isSafeImageFile(file),
    catch: unreadableImageFile(file),
  });
  if (safe.isErr()) return safe;
  if (!safe.value)
    return Result.err(new ImageFileError({ message: UNSHOWN_IMAGE_MESSAGE }));
  return Result.tryPromise({
    try: async () => {
      const src = await readFileAsDataUrl(file);
      return { src, ...(await loadImageDimensions(src)) };
    },
    catch: unreadableImageFile(file),
  });
};

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => {
      resolve(typeof reader.result === "string" ? reader.result : "");
    });
    reader.addEventListener("error", () => {
      reject(
        new ImageFileError({
          message: `The image file "${file.name}" could not be read; pick it again or choose another file.`,
          cause: reader.error,
        }),
      );
    });
    reader.readAsDataURL(file);
  });
}

function loadImageDimensions(
  src: string,
): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const safeSrc = sanitizeImageSrc(src);
    if (!safeSrc) {
      reject(new ImageFileError({ message: UNSHOWN_IMAGE_MESSAGE }));
      return;
    }
    const img = new Image();
    img.addEventListener("load", () => {
      resolve({
        width: img.naturalWidth || 1,
        height: img.naturalHeight || 1,
      });
    });
    img.addEventListener("error", () => {
      reject(
        new ImageFileError({
          message:
            "The image file could not be decoded; it may be damaged. Choose another file.",
        }),
      );
    });
    img.src = safeSrc;
  });
}
