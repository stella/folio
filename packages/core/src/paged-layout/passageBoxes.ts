/**
 * The boxes a highlighted passage is painted as. A projection measures one
 * rectangle per painted piece of text; drawn as they are, they leave seams
 * between formats and a ragged edge along a whole paragraph.
 */

import type { Node as PMNode, ResolvedPos } from "prosemirror-model";

import { buildCleanBlockText } from "../ai-edits/clean-text";
import type { SelectionRect } from "../layout-bridge/engine/selectionRects";
import { PARAGRAPH_CLASS_NAMES } from "../layout-painter/renderParagraph";
import {
  cellTextRotationDegrees,
  TABLE_CLASS_NAMES,
} from "../layout-painter/renderTable";
import { TEXTBOX_CLASS_NAMES } from "../layout-painter/renderTextBox";
import { expectTableCellAttrs } from "../prosemirror/attrs";
import { LAYOUT_IMAGE_CLASSES } from "../render-dom/imageClassNames";
import {
  measurePaintedBoxes,
  projectRangesToRects,
  type RangeProjectionContext,
} from "./rangeProjection";

/** Pieces of one line this close stand side by side. */
const SEAM = 2;

/** `turned` is text of a cell whose lines run up or down the page. */
type PassageExtent = "text" | "paragraph" | "turned";

const isOnLineOf = (rect: SelectionRect, line: SelectionRect): boolean => {
  const overlap =
    Math.min(rect.y + rect.height, line.y + line.height) -
    Math.max(rect.y, line.y);
  return (
    rect.pageIndex === line.pageIndex &&
    overlap > Math.min(rect.height, line.height) / 2
  );
};

const around = (one: SelectionRect, other: SelectionRect): SelectionRect => {
  const x = Math.min(one.x, other.x);
  const y = Math.min(one.y, other.y);
  return {
    pageIndex: one.pageIndex,
    x,
    y,
    width: Math.max(one.x + one.width, other.x + other.width) - x,
    height: Math.max(one.y + one.height, other.y + other.height) - y,
  };
};

const touches = (one: SelectionRect, other: SelectionRect): boolean =>
  one.x <= other.x + other.width + SEAM && other.x <= one.x + one.width + SEAM;

const overlaps = (one: SelectionRect, other: SelectionRect): boolean =>
  one.pageIndex === other.pageIndex &&
  Math.min(one.x + one.width, other.x + other.width) -
    Math.max(one.x, other.x) >
    SEAM &&
  Math.min(one.y + one.height, other.y + other.height) -
    Math.max(one.y, other.y) >
    SEAM;

/** Joins pieces until no two of one line touch. */
const joinLines = (rects: readonly SelectionRect[]): SelectionRect[] => {
  const lines: SelectionRect[] = [];
  for (const rect of rects) {
    // A space at a line's end is painted without a size.
    if (rect.height <= 0 || rect.width <= 0) {
      continue;
    }
    let joined = rect;
    let place = lines.length;
    const findTouching = () =>
      lines.findIndex(
        (line) => isOnLineOf(joined, line) && touches(joined, line),
      );
    for (let at = findTouching(); at !== -1; at = findTouching()) {
      for (const line of lines.splice(at, 1)) {
        joined = around(line, joined);
      }
      place = Math.min(place, at);
    }
    lines.splice(place, 0, joined);
  }
  return lines;
};

type PassageSurroundings = {
  /** What text runs beside: floating pictures, text boxes and tables. */
  floats: readonly SelectionRect[];
  /** The painted parts of paragraphs, one in each column. */
  fragments: readonly SelectionRect[];
};

/**
 * Joins the pieces of each line. A whole paragraph becomes one box on each page
 * or column it runs over, unless that box would cover something beside the text.
 */
export const passageBoxes = (
  rects: readonly SelectionRect[],
  extent: PassageExtent,
  { floats, fragments }: PassageSurroundings,
): SelectionRect[] => {
  if (extent === "turned") {
    return [...rects];
  }
  const lines = joinLines(rects);
  if (extent === "text") {
    return lines;
  }
  const isInOneFragment = (one: SelectionRect, other: SelectionRect) =>
    fragments.some(
      (fragment) => overlaps(fragment, one) && overlaps(fragment, other),
    );
  const columns: { box: SelectionRect; lines: SelectionRect[] }[] = [];
  let lastLine: SelectionRect | undefined;
  for (const line of lines) {
    const column = columns.at(-1);
    const startsOver =
      lastLine === undefined ||
      line.pageIndex !== lastLine.pageIndex ||
      line.y + line.height / 2 < lastLine.y ||
      // Apart at one height: the next column, or a gap within a line.
      (isOnLineOf(line, lastLine) && !isInOneFragment(line, lastLine));
    if (column === undefined || startsOver) {
      columns.push({ box: line, lines: [line] });
    } else {
      column.box = around(column.box, line);
      column.lines.push(line);
    }
    lastLine = line;
  }
  return columns.flatMap(({ box, lines: pieces }) => {
    // Text over a float is not beside it: a watermark, or the text's own box.
    const coversFloat = floats.some(
      (float) =>
        overlaps(float, box) && !pieces.some((line) => overlaps(float, line)),
    );
    return coversFloat ? pieces : [box];
  });
};

type Passage = { from: number; to: number };

const isInTurnedCell = ($position: ResolvedPos): boolean => {
  for (let depth = $position.depth; depth > 0; depth--) {
    const node = $position.node(depth);
    if (
      (node.type.name === "tableCell" || node.type.name === "tableHeader") &&
      cellTextRotationDegrees(expectTableCellAttrs(node).textDirection) !== 0
    ) {
      return true;
    }
  }
  return false;
};

/**
 * The passage from its first to its last visible character, and whether that is
 * all a paragraph shows. Reads the text a passage is searched in, so tracked
 * deletions do not count.
 */
export const readPassage = (
  doc: PMNode,
  { from, to }: Passage,
): Passage & { extent: PassageExtent } => {
  const asText = { from, to, extent: "text" } as const;
  if (from < 0 || to > doc.content.size) {
    return asText;
  }
  const $from = doc.resolve(from);
  if (isInTurnedCell($from)) {
    return { from, to, extent: "turned" };
  }
  if (!$from.parent.isTextblock || to > $from.end()) {
    return asText;
  }
  const { text, offsets } = buildCleanBlockText($from.parent, $from.before());
  const visible = [...text.matchAll(/\S/gu)].map(({ 0: character, index }) => ({
    from: offsets[index] ?? to,
    to: offsets[index + character.length] ?? to,
  }));
  const shown = visible.filter(
    (character) => character.from >= from && character.from < to,
  );
  const first = shown.at(0);
  const last = shown.at(-1);
  if (first === undefined || last === undefined) {
    return asText;
  }
  return {
    from: first.from,
    to: Math.min(last.to, to),
    extent: shown.length === visible.length ? "paragraph" : "text",
  };
};

const FLOAT_SELECTOR = [
  LAYOUT_IMAGE_CLASSES.pageFloatingImage,
  LAYOUT_IMAGE_CLASSES.cellFloatingImage,
  LAYOUT_IMAGE_CLASSES.blockImage,
  TEXTBOX_CLASS_NAMES.textBox,
  TABLE_CLASS_NAMES.table,
]
  .map((className) => `.${className}`)
  .join(", ");

/** The boxes to paint for a passage of `doc`, in page space. */
export const projectPassage = async (
  doc: PMNode | null,
  range: Passage,
  context: RangeProjectionContext,
): Promise<SelectionRect[]> => {
  const passage = doc
    ? readPassage(doc, range)
    : ({ ...range, extent: "text" } as const);
  const projected = await projectRangesToRects([passage], context);
  const rects = projected.at(0)?.rects ?? [];
  const pages = new Set(rects.map(({ pageIndex }) => pageIndex));
  const measure = (selector: string) =>
    passage.extent === "paragraph"
      ? measurePaintedBoxes(context.pagesContainer, selector, pages)
      : [];
  return passageBoxes(rects, passage.extent, {
    floats: measure(FLOAT_SELECTOR),
    fragments: measure(`.${PARAGRAPH_CLASS_NAMES.fragment}`),
  });
};
