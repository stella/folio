/**
 * The outline of a shape node: what a save writes and a page paints are read
 * from the same attributes here.
 */

import type { PresetLineDashVal } from "@stll/docx-core/model";

import type { ShapeOutline } from "../types/document";
import { presetDashForOutlineAttr } from "../types/documentEnumValues";
import { emuToStrokePixels, pixelsToEmu } from "../utils/units";
import type { AuthoredEmuAttrs, ShapeAttrs } from "./schema/nodes";

/**
 * The EMUs behind one pixel attribute of a drawing.
 *
 * `toProseDoc` carries the authored EMU beside every pixel value it derived,
 * because EMU → px → EMU does not land back on the same number. While the
 * pixel attribute still projects from the authored EMU nothing has moved it,
 * so the document gets its own value back; once an editor command has, the
 * pixel attribute is the truth and converts.
 */
export const emuFromPixels = <Key extends string>(
  px: number,
  key: Key,
  authored: AuthoredEmuAttrs<Key> | undefined,
  project: (emu: number) => number,
): number => {
  const emu = authored?.[key];
  return emu !== undefined && project(emu) === px ? emu : pixelsToEmu(px);
};

/**
 * The dash an `outlineStyle` attribute names.
 *
 * `"none"` is the explicit no-outline sentinel rather than a dash, so it
 * returns undefined here: the serializer's no-outline guard drops the `<a:ln>`
 * before this is called.
 */
export function normalizeShapeOutlineDash(
  style: string | undefined,
): PresetLineDashVal | undefined {
  const dash = presetDashForOutlineAttr(style);
  return dash === undefined || dash === "none" ? undefined : dash;
}

/**
 * `outlineStyle: "none"` is the explicit "no outline" sentinel (see
 * OUTLINE_STYLE_ATTR_VALUES): there is no outline even if other outline
 * attributes (a leftover color or width) linger on the node.
 */
export const shapeOutlineFromAttrs = (
  attrs: ShapeAttrs,
): ShapeOutline | undefined => {
  if (attrs.outlineStyle === "none") return undefined;
  const outline: ShapeOutline = {};
  if (attrs.outlineWidth !== undefined) {
    outline.width = emuFromPixels(
      attrs.outlineWidth,
      "outlineWidth",
      attrs._docxAuthoredEmu,
      emuToStrokePixels,
    );
  }
  const dash = normalizeShapeOutlineDash(attrs.outlineStyle);
  if (dash !== undefined) outline.dash = dash;
  if (attrs.outlineCap) outline.cap = attrs.outlineCap;
  if (attrs.outlineJoin) outline.join = attrs.outlineJoin;
  if (attrs.outlineHeadEnd) outline.headEnd = attrs.outlineHeadEnd;
  if (attrs.outlineTailEnd) outline.tailEnd = attrs.outlineTailEnd;
  if (attrs.outlineColor) outline.color = structuredClone(attrs.outlineColor);
  return Object.keys(outline).length === 0 ? undefined : outline;
};
