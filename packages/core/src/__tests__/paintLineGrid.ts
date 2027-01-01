import { itemAt } from "../../../../test/itemAt";
import { descendantTextNodes } from "../layout-bridge/dom/textStreamDom";
import type { MeasuredLine, ParagraphBlock } from "../layout-engine/types";
import { testPageFields } from "../layout-painter/__tests__/testPageFields";
import { renderLine } from "../layout-painter/renderParagraph";

export const CHAR = 7;
export const LINE = 20;

const rectAt = (left: number, line: number, width: number) =>
  new DOMRect(left, line * LINE, width, LINE);

/** Paint the lines and give every letter a place on a grid. */
export const paintLineGrid = (
  block: ParagraphBlock,
  lines: readonly MeasuredLine[],
) => {
  const container = document.createElement("div");
  const content = document.createElement("div");
  content.className = "layout-page-content";
  const paragraph = document.createElement("div");
  paragraph.className = "layout-paragraph";
  content.append(paragraph);
  container.append(content);
  document.body.append(container);
  const letters = new Map<Text, { line: number; column: number }>();
  const painted = lines.map((line, index) => {
    const element = renderLine(block, line, undefined, document, {
      context: { ...testPageFields(), section: "body" },
      availableWidth: 600,
      isLastLine: index === lines.length - 1,
      isFirstLine: index === 0,
      finalLineStretches: false,
      tabStops: [],
      leftIndentPx: 0,
      lineRightEdgePx: 600,
    });
    paragraph.append(element);
    let column = 0;
    for (const text of descendantTextNodes(element)) {
      letters.set(text, { line: index, column });
      column += text.length;
    }
    const spans = Array.from(
      element.querySelectorAll<HTMLElement>("span.layout-run-text"),
    );
    for (const span of spans) {
      const nodes = descendantTextNodes(span);
      const first = letters.get(itemAt(nodes, 0));
      const length = nodes.reduce((sum, node) => sum + node.length, 0);
      span.getBoundingClientRect = () =>
        rectAt((first?.column ?? 0) * CHAR, index, length * CHAR);
    }
    return { element, spans, columns: column };
  });
  const measure = document.createRange;
  document.createRange = () => {
    const range = measure.call(document);
    range.getBoundingClientRect = () => {
      const place =
        range.startContainer instanceof Text
          ? letters.get(range.startContainer)
          : undefined;
      return place === undefined
        ? rectAt(0, 0, 0)
        : rectAt((place.column + range.startOffset) * CHAR, place.line, 0);
    };
    return range;
  };
  return {
    container,
    painted,
    release: () => {
      document.createRange = measure;
      container.remove();
    },
  };
};
