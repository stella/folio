/**
 * Images for `folio fill`: read a PNG or JPEG's pixel size and resolution
 * from its header, size it for the page, and spell the inline drawing that
 * shows it.
 */

import { panic, Result } from "better-result";
import { stat } from "node:fs/promises";
import path from "node:path";

import { parseXml } from "@stll/folio-core/docx/xmlParser";

import { childElements, type XmlElement } from "./ooxml-package";

export type ImageFormat = "png" | "jpeg";

/** What fill needs of an image file to place it. */
export type ImageMedia = {
  bytes: Uint8Array;
  format: ImageFormat;
  widthPx: number;
  heightPx: number;
  /** Dots per inch across and down; 96 when the file states none. */
  dpiX: number;
  dpiY: number;
};

export const IMAGE_CONTENT_TYPES: Readonly<Record<ImageFormat, string>> = {
  png: "image/png",
  jpeg: "image/jpeg",
};

const DEFAULT_DPI = 96;
const EMU_PER_INCH = 914_400;
export const EMU_PER_CM = 360_000;
/** English Metric Units in a twentieth of a point. */
export const EMU_PER_TWIP = 635;
/** Share of the text height an image may take, leaving room for spacing and a caption. */
const MAX_HEIGHT_SHARE = 0.9;

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

const u32 = (bytes: Uint8Array, at: number): number =>
  ((bytes[at] ?? 0) * 0x1_00_00_00 +
    ((bytes[at + 1] ?? 0) << 16) +
    ((bytes[at + 2] ?? 0) << 8) +
    (bytes[at + 3] ?? 0)) >>>
  0;

const u16 = (bytes: Uint8Array, at: number): number =>
  ((bytes[at] ?? 0) << 8) + (bytes[at + 1] ?? 0);

/** Whether the bytes at `at` spell the ASCII `tag`. */
const spells = (bytes: Uint8Array, at: number, tag: string): boolean =>
  [...tag].every((char, index) => bytes[at + index] === char.charCodeAt(0));

const usableDpi = (dpi: number): number =>
  Number.isFinite(dpi) && dpi >= 1 ? dpi : DEFAULT_DPI;

const pngMedia = (bytes: Uint8Array): ImageMedia | string => {
  if (bytes.length < 33 || !spells(bytes, 12, "IHDR"))
    return "the PNG has no IHDR header";
  const widthPx = u32(bytes, 16);
  const heightPx = u32(bytes, 20);
  let dpiX = DEFAULT_DPI;
  let dpiY = DEFAULT_DPI;
  // pHYs, when present, comes before the first IDAT.
  for (let at = 8; at + 8 <= bytes.length;) {
    const length = u32(bytes, at);
    if (spells(bytes, at + 4, "IDAT") || spells(bytes, at + 4, "IEND")) break;
    if (spells(bytes, at + 4, "pHYs") && length >= 9 && bytes[at + 16] === 1) {
      // Pixels per metre, which rounds 192 dpi to 7559: read back as whole dots per inch.
      dpiX = usableDpi(Math.round(u32(bytes, at + 8) * 0.0254));
      dpiY = usableDpi(Math.round(u32(bytes, at + 12) * 0.0254));
      break;
    }
    at += 12 + length;
  }
  return { bytes, format: "png", widthPx, heightPx, dpiX, dpiY };
};

/** Start-of-frame markers: SOF0-SOF15 but DHT (C4), JPG (C8) and DAC (CC). */
const isStartOfFrame = (marker: number): boolean =>
  marker >= 0xc0 &&
  marker <= 0xcf &&
  marker !== 0xc4 &&
  marker !== 0xc8 &&
  marker !== 0xcc;

const jpegMedia = (bytes: Uint8Array): ImageMedia | string => {
  let dpiX = DEFAULT_DPI;
  let dpiY = DEFAULT_DPI;
  for (let at = 2; at + 4 <= bytes.length;) {
    if (bytes[at] !== 0xff) return "the JPEG has a malformed segment";
    const marker = bytes[at + 1] ?? 0;
    if (marker === 0xff) {
      at += 1;
      continue;
    }
    if (marker === 0xd8 || (marker >= 0xd0 && marker <= 0xd7)) {
      at += 2;
      continue;
    }
    if (marker === 0xd9 || marker === 0xda) break;
    const length = u16(bytes, at + 2);
    if (length < 2) return "the JPEG has a malformed segment";
    const data = at + 4;
    if (marker === 0xe0 && spells(bytes, data, "JFIF\0")) {
      const units = bytes[data + 7];
      const x = u16(bytes, data + 8);
      const y = u16(bytes, data + 10);
      if (units === 1) {
        dpiX = usableDpi(x);
        dpiY = usableDpi(y);
      } else if (units === 2) {
        dpiX = usableDpi(x * 2.54);
        dpiY = usableDpi(y * 2.54);
      }
    }
    if (isStartOfFrame(marker)) {
      const heightPx = u16(bytes, data + 1);
      const widthPx = u16(bytes, data + 3);
      return { bytes, format: "jpeg", widthPx, heightPx, dpiX, dpiY };
    }
    at += 2 + length;
  }
  return "the JPEG has no frame header";
};

/**
 * The image a file holds, or why it cannot be placed. Only PNG and JPEG
 * are read; the format comes from the bytes, not the file name.
 */
export const imageMediaOf = (bytes: Uint8Array): ImageMedia | string => {
  let media: ImageMedia | string;
  if (PNG_SIGNATURE.every((byte, index) => bytes[index] === byte)) {
    media = pngMedia(bytes);
  } else if (bytes[0] === 0xff && bytes[1] === 0xd8) {
    media = jpegMedia(bytes);
  } else {
    return "it is not a PNG or JPEG image";
  }
  if (typeof media === "string") return media;
  if (media.widthPx < 1 || media.heightPx < 1)
    return "the image states no pixel size";
  return media;
};

type FitOptions = {
  media: ImageMedia;
  /** The requested width, in centimetres. */
  widthCm?: number | undefined;
  /** The section's text width and height, in twentieths of a point. */
  textWidth: number;
  textHeight: number;
};

/**
 * The image's size in EMU: its natural size (pixels at its resolution) or
 * the requested width, shrunk to the text width and to nine tenths of the
 * text height, keeping its aspect ratio.
 */
export const fitImage = ({
  media,
  widthCm,
  textWidth,
  textHeight,
}: FitOptions): { cx: number; cy: number; shrunk: boolean } => {
  const naturalX = (media.widthPx / media.dpiX) * EMU_PER_INCH;
  const naturalY = (media.heightPx / media.dpiY) * EMU_PER_INCH;
  const ratio = naturalY / naturalX;
  let cx = widthCm === undefined ? naturalX : widthCm * EMU_PER_CM;
  const maxX = textWidth * EMU_PER_TWIP;
  const maxY = textHeight * EMU_PER_TWIP * MAX_HEIGHT_SHARE;
  const scale = Math.min(1, maxX / cx, maxY / (cx * ratio));
  cx *= scale;
  return {
    cx: Math.max(1, Math.round(cx)),
    cy: Math.max(1, Math.round(cx * ratio)),
    shrunk: widthCm !== undefined && scale < 1,
  };
};

const TRANSITIONAL = {
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
} as const;

const STRICT = {
  wp: "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
  a: "http://purl.oclc.org/ooxml/drawingml/main",
  pic: "http://purl.oclc.org/ooxml/drawingml/picture",
  r: "http://purl.oclc.org/ooxml/officeDocument/relationships",
} as const;

const attribute = (value: string): string =>
  value
    .replaceAll("&", "&amp;")
    .replaceAll('"', "&quot;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");

type InlineOptions = {
  /** The `wp:docPr` id, unique in the document. */
  id: number;
  relationshipId: string;
  cx: number;
  cy: number;
  alt: string;
  strict: boolean;
};

/** The `wp:inline` a `w:drawing` holds, declaring its own namespaces. */
export const inlineDrawing = ({
  id,
  relationshipId,
  cx,
  cy,
  alt,
  strict,
}: InlineOptions): XmlElement => {
  const ns = strict ? STRICT : TRANSITIONAL;
  const name = `Picture ${String(id)}`;
  const descr = alt === "" ? "" : ` descr="${attribute(alt)}"`;
  const extent = `cx="${String(cx)}" cy="${String(cy)}"`;
  const xml =
    `<wp:inline xmlns:wp="${ns.wp}" xmlns:a="${ns.a}" xmlns:pic="${ns.pic}" xmlns:r="${ns.r}" distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent ${extent}/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${String(id)}" name="${name}"${descr}/>` +
    `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
    `<a:graphic><a:graphicData uri="${ns.pic}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="${String(id)}" name="${name}"${descr}/><pic:cNvPicPr><a:picLocks noChangeAspect="1" noChangeArrowheads="1"/></pic:cNvPicPr></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${attribute(relationshipId)}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${extent}/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline>`;
  return (
    childElements(parseXml(xml)).at(0) ??
    panic("An inline drawing failed to parse")
  );
};

/**
 * Image block paths read from a blocks file: a relative path names a file
 * beside the blocks file when one is there, and is left to resolve against
 * the current directory otherwise.
 */
export const imagePathsBeside = async (
  blocks: unknown,
  folder: string,
): Promise<unknown> => {
  if (!Array.isArray(blocks)) return blocks;
  const resolved: unknown[] = [];
  for (const block of blocks as unknown[]) {
    const record =
      typeof block === "object" && block !== null && !Array.isArray(block)
        ? (block as Record<string, unknown>)
        : undefined;
    const file = record?.["path"];
    if (
      record === undefined ||
      record["type"] !== "image" ||
      typeof file !== "string" ||
      path.isAbsolute(file)
    ) {
      resolved.push(block);
      continue;
    }
    const beside = path.resolve(folder, file);
    const found = await Result.tryPromise(() => stat(beside));
    resolved.push(
      found.isOk() && found.value.isFile()
        ? { ...record, path: beside }
        : block,
    );
  }
  return resolved;
};
