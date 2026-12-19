import { metafileNumberText as numberText } from "./metafileSvgShared";

export const EMF_PLUS_SIGNATURE = 0x2b46_4d45;
export const EMF_PLUS_HEADER = 0x4001;
const END = 0x4002;
const FILL_RECTS = 0x400a;
const FILL_ELLIPSE = 0x400e;
const INLINE_COLOR = 0x8000;
const COMPRESSED = 0x4000;
const HEADER_BYTES = 12;

type PlusStream = {
  comments: readonly DataView[];
  origin: { left: number; top: number };
  maxCoordinate: number;
  maxShapes: number;
  maxRecords: number;
};

/** MS-EMFPLUS 2.3.4. Fill records share the same Rect/RectF encoding.
 * Decode only complete streams in device coordinates with opaque inline
 * brushes. A transform, object reference or other drawing needs full playback.
 */
export const renderPlusStream = ({
  comments,
  origin,
  maxCoordinate,
  maxShapes,
  maxRecords,
}: PlusStream): string[] | null => {
  const elements: string[] = [];
  let records = 0;
  let ended = false;
  for (const view of comments) {
    if (
      view.byteLength < 16 + HEADER_BYTES ||
      view.getUint32(8, true) !== view.byteLength - 12 ||
      view.getUint32(12, true) !== EMF_PLUS_SIGNATURE
    )
      return null;
    let offset = 16;
    while (offset < view.byteLength) {
      records++;
      if (
        ended ||
        records > maxRecords ||
        view.byteLength - offset < HEADER_BYTES
      )
        return null;
      const type = view.getUint16(offset, true);
      const flags = view.getUint16(offset + 2, true);
      const size = view.getUint32(offset + 4, true);
      const length = view.getUint32(offset + 8, true);
      if (size !== HEADER_BYTES + length || size > view.byteLength - offset)
        return null;
      const data = offset + HEADER_BYTES;
      offset += size;
      if (records === 1) {
        if (type !== EMF_PLUS_HEADER || length !== 16) return null;
        continue;
      }
      if (type === END) {
        if (length !== 0) return null;
        ended = true;
        continue;
      }
      if (type !== FILL_RECTS && type !== FILL_ELLIPSE) return null;
      const prefix = type === FILL_RECTS ? 8 : 4;
      if (length < prefix || !(flags & INLINE_COLOR)) return null;
      const color = view.getUint32(data, true);
      if (color >>> 24 !== 255) return null;
      const fill = "#" + (color & 0xffffff).toString(16).padStart(6, "0");
      const count = type === FILL_RECTS ? view.getUint32(data + 4, true) : 1;
      const stride = flags & COMPRESSED ? 2 : 4;
      if (
        !count ||
        count > maxShapes - elements.length ||
        length !== prefix + count * 4 * stride
      )
        return null;
      const read = (at: number) =>
        stride === 2 ? view.getInt16(at, true) : view.getFloat32(at, true);
      for (let at = data + prefix; at < offset; at += stride * 4) {
        const x = read(at) - origin.left;
        const y = read(at + stride) - origin.top;
        const width = read(at + 2 * stride);
        const height = read(at + 3 * stride);
        if (
          width <= 0 ||
          height <= 0 ||
          ![x, y, x + width, y + height].every(
            (value) => Math.abs(value) <= maxCoordinate,
          )
        )
          return null;
        elements.push(
          type === FILL_RECTS
            ? `<rect x="${numberText(x)}" y="${numberText(y)}" width="${numberText(width)}" height="${numberText(height)}" fill="${fill}"/>`
            : `<ellipse cx="${numberText(x + width / 2)}" cy="${numberText(y + height / 2)}" rx="${numberText(width / 2)}" ry="${numberText(height / 2)}" fill="${fill}"/>`,
        );
      }
    }
  }
  return ended && elements.length ? elements : null;
};
