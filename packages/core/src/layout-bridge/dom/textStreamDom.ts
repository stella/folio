import { TEMPLATE_PREVIEW_RUN_CLASS } from "../../internal/templatePreviewRunClass";
import { readPaintedEnd, readPaintedStart } from "../../utils/paintedPositions";

export type TextBoundary = { node: Text; offset: number };

export type PaintedSpanRangeMeasurement =
  | { type: "outside" }
  | { type: "element"; rect: DOMRect }
  | { type: "text"; rects: DOMRect[] };

const TEXT_NODE_TYPE = 3;

const isTextNode = (node: Node): node is Text =>
  node.nodeType === TEXT_NODE_TYPE;

/** Treat every descendant text node as one logical character stream. */
export const descendantTextNodes = (root: Node): Text[] => {
  const nodes: Text[] = [];
  const visit = (node: Node): void => {
    if (isTextNode(node)) {
      nodes.push(node);
      return;
    }
    for (const child of node.childNodes) visit(child);
  };
  visit(root);
  return nodes;
};

export const totalTextLength = (nodes: readonly Text[]): number => {
  let length = 0;
  for (const node of nodes) length += node.length;
  return length;
};

type PaintedTextOffsetOptions = {
  pmStart: number;
  pmEnd: number;
  pmPosition: number;
  textLength: number;
};

/**
 * Where a position stands in a span's painted text. The span's ends are the
 * text's ends whatever its length: a template value or a field result has more
 * or fewer characters than the positions it stands for.
 */
export const paintedTextOffset = ({
  pmStart,
  pmEnd,
  pmPosition,
  textLength,
}: PaintedTextOffsetOptions): number => {
  if (pmPosition >= pmEnd) return textLength;
  if (pmEnd - pmStart === 1) return 0;
  return Math.max(0, Math.min(textLength, pmPosition - pmStart));
};

/**
 * Whether the reader meets a painted span as one piece: a field result, or a
 * value painted in place of its marker, whose characters are none of the
 * document's. A place inside one is one of its ends.
 */
export const isPaintedAsOnePiece = (
  span: HTMLElement,
  textLength: number,
): boolean => {
  if (span.classList.contains(TEMPLATE_PREVIEW_RUN_CLASS)) return true;
  const start = readPaintedStart(span);
  const end = readPaintedEnd(span);
  return (
    textLength > 1 &&
    start !== undefined &&
    end !== undefined &&
    end - start === 1
  );
};

/**
 * Whether the caret at a position stands in a span. A value painted in more
 * than one span gives each its marker's range: the caret before it is in the
 * first, the one after it in the last.
 */
export const spanHoldsCaret = (
  span: HTMLElement,
  pmPosition: number,
): boolean => {
  const start = readPaintedStart(span) ?? Number.NaN;
  const end = readPaintedEnd(span) ?? Number.NaN;
  if (!(pmPosition >= start && pmPosition <= end)) return false;
  const shown = span.dataset["templatePreviewEnd"];
  if (shown === undefined) return true;
  return shown === (pmPosition === start ? "start" : "end");
};

/**
 * The end of the marker a pointer over or beside a span of a value resolves
 * to. A span that shows one of them is that end, wherever in it the pointer
 * is; any other leaves it to the nearer side.
 */
export const shownPreviewEndPosition = (
  span: HTMLElement,
): number | undefined => {
  switch (span.dataset["templatePreviewEnd"]) {
    case "start":
      return readPaintedStart(span);
    case "end":
      return readPaintedEnd(span);
    default:
      return undefined;
  }
};

/** Where a position stands in the text a span paints. */
export const spanTextOffset = (
  span: HTMLElement,
  pmPosition: number,
  textLength: number,
): number => {
  const pmStart = readPaintedStart(span) ?? Number.NaN;
  const pmEnd = readPaintedEnd(span) ?? Number.NaN;
  if (pmPosition > pmStart && isPaintedAsOnePiece(span, textLength))
    return textLength;
  return paintedTextOffset({ pmStart, pmEnd, pmPosition, textLength });
};

export const textBoundaryAt = (
  nodes: readonly Text[],
  offset: number,
  edge: "start" | "end",
): TextBoundary | null => {
  let consumed = 0;
  for (const [index, node] of nodes.entries()) {
    const next = consumed + node.length;
    const ownsBoundary =
      offset < next ||
      (edge === "end" && offset === next) ||
      index === nodes.length - 1;
    if (ownsBoundary) {
      return {
        node,
        offset: Math.max(0, Math.min(node.length, offset - consumed)),
      };
    }
    consumed = next;
  }
  return null;
};

export const logicalTextOffset = (
  nodes: readonly Text[],
  target: Node,
  offset: number,
): number | null => {
  let consumed = 0;
  for (const text of nodes) {
    if (text === target) {
      return consumed + Math.max(0, Math.min(text.length, offset));
    }
    consumed += text.length;
  }
  return null;
};

export const createTextStreamRange = (
  element: HTMLElement,
  startOffset: number,
  endOffset: number,
): Range | null => {
  const nodes = descendantTextNodes(element);
  const length = totalTextLength(nodes);
  const boundedStart = Math.max(0, Math.min(length, startOffset));
  const boundedEnd = Math.max(0, Math.min(length, endOffset));
  const start = textBoundaryAt(nodes, boundedStart, "start");
  const end = textBoundaryAt(
    nodes,
    boundedEnd,
    boundedStart === boundedEnd ? "start" : "end",
  );
  if (!start || !end) return null;

  const range = element.ownerDocument.createRange();
  range.setStart(start.node, start.offset);
  range.setEnd(end.node, end.offset);
  return range;
};

/** Measure the intersecting portion of one painted position span. */
export const measurePaintedSpanRange = (
  element: HTMLElement,
  from: number,
  to: number,
): PaintedSpanRangeMeasurement => {
  const pmStart = readPaintedStart(element) ?? Number.NaN;
  const pmEnd = readPaintedEnd(element) ?? Number.NaN;
  if (
    !Number.isFinite(pmStart) ||
    !Number.isFinite(pmEnd) ||
    pmEnd <= from ||
    pmStart >= to
  ) {
    return { type: "outside" };
  }
  if (element.classList.contains("layout-run-tab")) {
    return { type: "element", rect: element.getBoundingClientRect() };
  }

  const textNodes = descendantTextNodes(element);
  const textLength = totalTextLength(textNodes);
  const isOnePiece = isPaintedAsOnePiece(element, textLength);
  const startOffset = isOnePiece
    ? 0
    : spanTextOffset(element, from, textLength);
  const endOffset = isOnePiece
    ? textLength
    : spanTextOffset(element, to, textLength);
  if (startOffset >= endOffset) return { type: "outside" };

  const range = createTextStreamRange(element, startOffset, endOffset);
  return range
    ? { type: "text", rects: Array.from(range.getClientRects()) }
    : { type: "outside" };
};
