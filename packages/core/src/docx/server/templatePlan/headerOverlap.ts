/**
 * Whether a picture the source's header content brings lies over one of the
 * template's own in the same header: a logo of the document drawn on the
 * firm's logo.
 *
 * The pictures are placed as a word processor places them on the page, to
 * the extent the header's markup says: an inline picture at its line, at the
 * left margin, centred or at the right margin as its paragraph is aligned;
 * a floating one by its horizontal and vertical position (an offset or an
 * alignment from the page, a margin or its paragraph). The lines of a header
 * stack from the header's distance from the top, a line of text one line
 * high, a line with a picture as high as the picture. That is close enough
 * to tell a picture drawn over another from one beside it; it is no layout.
 */
import { getLocalName, type XmlElement } from "../../xmlParser";
import { elementChildren, wAttr, wChild, wName } from "./xml";

/** English Metric Units per twentieth of a point. */
const EMU_PER_TWIP = 635;
/** The height of a line of text in a header, in EMU: 12 pt. */
const LINE_HEIGHT = 152_400;
/** The share of the smaller picture two pictures must cover of each other. */
const OVERLAP_SHARE = 0.2;

/** A page's size and margins, in EMU. */
export type PageGeometry = {
  width: number;
  height: number;
  top: number;
  bottom: number;
  left: number;
  right: number;
  /** The header's distance from the top of the page. */
  header: number;
};

type Box = { x0: number; y0: number; x1: number; y1: number };

const twipsOf = (element: XmlElement | null, name: string): number | null => {
  const value = Number.parseInt(wAttr(element, name) ?? "", 10);
  return Number.isFinite(value) ? value * EMU_PER_TWIP : null;
};

/** The page of a section, or null where it does not state its size. */
export const pageGeometryOf = (
  sectPr: XmlElement | null,
): PageGeometry | null => {
  const size = wChild(sectPr, "pgSz");
  const margins = wChild(sectPr, "pgMar");
  const width = twipsOf(size, "w");
  const height = twipsOf(size, "h");
  if (width === null || height === null) {
    return null;
  }
  return {
    width,
    height,
    top: twipsOf(margins, "top") ?? 0,
    bottom: twipsOf(margins, "bottom") ?? 0,
    left: twipsOf(margins, "left") ?? 0,
    right: twipsOf(margins, "right") ?? 0,
    header: twipsOf(margins, "header") ?? 0,
  };
};

/** The first child of `element` with the local name, in any namespace. */
const childNamed = (
  element: XmlElement | null | undefined,
  name: string,
): XmlElement | null =>
  elementChildren(element).find(
    (child) => getLocalName(child.name ?? "") === name,
  ) ?? null;

const textOf = (element: XmlElement | null): string =>
  (element?.elements ?? [])
    .map((child) => (child.type === "text" ? String(child.text ?? "") : ""))
    .join("")
    .trim();

const numberOf = (element: XmlElement | null): number | null => {
  const value = Number.parseInt(textOf(element), 10);
  return Number.isFinite(value) ? value : null;
};

const attributeNumber = (
  element: XmlElement | null,
  name: string,
): number | null => {
  const value = Number.parseInt(String(element?.attributes?.[name] ?? ""), 10);
  return Number.isFinite(value) ? value : null;
};

/** Where a span of `size` starts on one axis of an area [start, end]. */
const placed = (
  position: XmlElement | null,
  area: readonly [number, number],
  size: number,
): number => {
  const [start, end] = area;
  const offset = numberOf(childNamed(position, "posOffset"));
  if (offset !== null) {
    return start + offset;
  }
  switch (textOf(childNamed(position, "align"))) {
    case "right":
    case "bottom":
    case "outside":
      return end - size;
    case "center":
      return (start + end - size) / 2;
    default:
      return start;
  }
};

/** The area a position is measured from, on the horizontal axis. */
const horizontalArea = (
  from: string,
  page: PageGeometry,
): readonly [number, number] => {
  switch (from) {
    case "page":
      return [0, page.width];
    case "leftMargin":
      return [0, page.left];
    case "rightMargin":
    case "outsideMargin":
      return [page.width - page.right, page.width];
    default:
      return [page.left, page.width - page.right];
  }
};

/** The area a position is measured from, on the vertical axis; a paragraph
 *  or a line is measured from where its paragraph stands. */
const verticalArea = (
  from: string,
  page: PageGeometry,
  line: number,
): readonly [number, number] => {
  switch (from) {
    case "page":
      return [0, page.height];
    case "topMargin":
      return [0, page.top];
    case "bottomMargin":
      return [page.height - page.bottom, page.height];
    case "margin":
      return [page.top, page.height - page.bottom];
    default:
      return [line, line];
  }
};

/** The drawings (`w:drawing`) a paragraph holds, inline or floating. */
const drawingsOf = (paragraph: XmlElement): XmlElement[] => {
  const found: XmlElement[] = [];
  const stack = [...elementChildren(paragraph)];
  while (stack.length > 0) {
    const node = stack.pop();
    if (node === undefined) {
      continue;
    }
    if (wName(node) === "drawing") {
      found.push(...elementChildren(node));
      continue;
    }
    // Text boxes hold paragraphs of their own; their pictures are theirs.
    if (wName(node) === "txbxContent") {
      continue;
    }
    stack.push(...elementChildren(node));
  }
  return found;
};

type Laid = { boxes: Box[]; height: number };

/** The pictures of one paragraph standing at `line`, and its height. */
const layParagraph = (
  paragraph: XmlElement,
  line: number,
  page: PageGeometry,
): Laid => {
  const alignment = wAttr(wChild(wChild(paragraph, "pPr"), "jc"), "val");
  const boxes: Box[] = [];
  let height = LINE_HEIGHT;
  for (const drawing of drawingsOf(paragraph)) {
    const extent = childNamed(drawing, "extent");
    const cx = attributeNumber(extent, "cx");
    const cy = attributeNumber(extent, "cy");
    if (cx === null || cy === null || cx <= 0 || cy <= 0) {
      continue;
    }
    const kind = getLocalName(drawing.name ?? "");
    if (kind === "inline") {
      const [start, end] = horizontalArea("margin", page);
      let x0 = start;
      if (alignment === "center") {
        x0 = (start + end - cx) / 2;
      } else if (alignment === "right" || alignment === "end") {
        x0 = end - cx;
      }
      boxes.push({ x0, y0: line, x1: x0 + cx, y1: line + cy });
      height = Math.max(height, cy);
    } else if (kind === "anchor") {
      const horizontal = childNamed(drawing, "positionH");
      const vertical = childNamed(drawing, "positionV");
      const x0 = placed(
        horizontal,
        horizontalArea(
          String(horizontal?.attributes?.["relativeFrom"] ?? ""),
          page,
        ),
        cx,
      );
      const y0 = placed(
        vertical,
        verticalArea(
          String(vertical?.attributes?.["relativeFrom"] ?? ""),
          page,
          line,
        ),
        cy,
      );
      boxes.push({ x0, y0, x1: x0 + cx, y1: y0 + cy });
    }
  }
  return { boxes, height };
};

/** The paragraphs of a header's blocks in order, those of its tables too. */
const paragraphsOf = (blocks: readonly XmlElement[]): XmlElement[] => {
  const out: XmlElement[] = [];
  const visit = (element: XmlElement): void => {
    if (wName(element) === "p") {
      out.push(element);
      return;
    }
    for (const child of elementChildren(element)) {
      visit(child);
    }
  };
  for (const block of blocks) {
    visit(block);
  }
  return out;
};

/** The pictures of a header's blocks stacked from `line`, and where the
 *  next line stands. */
const lay = (
  blocks: readonly XmlElement[],
  line: number,
  page: PageGeometry,
): { boxes: Box[]; next: number } => {
  const boxes: Box[] = [];
  let next = line;
  for (const paragraph of paragraphsOf(blocks)) {
    const laid = layParagraph(paragraph, next, page);
    boxes.push(...laid.boxes);
    next += laid.height;
  }
  return { boxes, next };
};

const area = ({ x0, y0, x1, y1 }: Box): number =>
  Math.max(0, x1 - x0) * Math.max(0, y1 - y0);

const covers = (a: Box, b: Box): boolean => {
  const shared = area({
    x0: Math.max(a.x0, b.x0),
    y0: Math.max(a.y0, b.y0),
    x1: Math.min(a.x1, b.x1),
    y1: Math.min(a.y1, b.y1),
  });
  return shared > OVERLAP_SHARE * Math.min(area(a), area(b));
};

/**
 * Whether a header that shows the template's blocks and then the source's
 * draws a picture of the source's over one of the template's.
 */
export const picturesOverlap = (
  templateBlocks: readonly XmlElement[],
  sourceBlocks: readonly XmlElement[],
  page: PageGeometry,
): boolean => {
  const template = lay(templateBlocks, page.header, page);
  const source = lay(sourceBlocks, template.next, page);
  return source.boxes.some((box) =>
    template.boxes.some((own) => covers(box, own)),
  );
};
