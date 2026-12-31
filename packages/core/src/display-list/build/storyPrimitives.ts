/**
 * Stacked story blocks: the header, the footer and a footnote body.
 *
 * These three are not fragments. The layout engine paginates the body only, so
 * a story arrives as a `(blocks, measures)` pair already measured against its
 * own width, and whoever paints it stacks the blocks itself. Every block is
 * then handed to the *same* paragraph, table, image and text-box builders the
 * body uses: a second text painter for headers is exactly how a header comes to
 * disagree with the body about a tab stop or a justified space.
 *
 * The stacking rules differ between the two callers and both are the painter's:
 * `renderFootnoteContent` advances by the measured height of every block, while
 * `renderHeaderFooterContent` honours explicit `w:spacing w:before`, offsets an
 * inline table by `w:jc`/`w:tblInd`, and lets a floating or page-anchored
 * object out of the flow entirely.
 */

import {
  type HeaderFooterLayoutInfo,
  headerFooterSpaceBefore,
  isPositionedHeaderFooterTextBoxBlock,
  resolveHeaderFooterFloatingTablePosition,
  resolveHeaderFooterTextBoxPosition,
} from "../../layout-engine/measure/headerFooterPlacement";
import { noteSpaceBefore } from "../../layout-engine/measure/storyParagraphSpacing";
import { resolveTableInlineOffset } from "../../layout-engine/measure/tableInlinePlacement";
import type {
  FlowBlock,
  ImageBlock,
  ImageRun,
  Measure,
  Page,
  ParagraphBlock,
} from "../../layout-engine/types";
import { resolveAnchoredImagePosition } from "../../layout-painter/anchoredImagePosition";
import { isFloatingImageRun } from "../../layout-painter/renderUtils";
import type { ParagraphGroupNeighbor } from "../../utils/paragraphGrouping";
import { HIT_REGION_KINDS } from "../primitives";
import { UNSUPPORTED_CONSTRUCT } from "../unsupportedConstructs";
import type { BuildContext } from "./buildContext";
import { paintImage, paintImageFragment } from "./imagePrimitives";
import { paintParagraphFragment } from "./paragraphPrimitives";
import {
  blockRegion,
  type DeferredPaint,
  type PageComposer,
  storyBlockRegion,
} from "./regions";
import { tableFragmentPaint } from "./tablePrimitives";
import { paintTextBoxFragment } from "./textBoxPrimitives";
import { unsupportedItem, unsupportedRunItem } from "./unsupported";

const isAnchoredImage = (block: ImageBlock): boolean =>
  block.anchor?.isAnchored === true;

type PaintStoryBlockOptions = {
  readonly composer: PageComposer;
  readonly block: FlowBlock;
  readonly measure: Measure;
  readonly xPx: number;
  readonly yPx: number;
  /** The space a paragraph holds above its lines. */
  readonly spaceBeforePx?: number;
  readonly widthPx: number;
  readonly context: BuildContext;
  /** Names the story in an `unsupported` entry, e.g. `"footnote 3"`. */
  readonly label: string;
  readonly prevParagraph?: ParagraphGroupNeighbor;
  readonly nextParagraph?: ParagraphGroupNeighbor;
};

/** One block of a story, painted at an absolute page position. */
const paintStoryBlock = ({
  composer,
  block,
  measure,
  xPx,
  yPx,
  spaceBeforePx = 0,
  widthPx,
  context,
  label,
  prevParagraph,
  nextParagraph,
}: PaintStoryBlockOptions): void => {
  if (block.kind === "paragraph" && measure.kind === "paragraph") {
    const fragment = {
      kind: "paragraph",
      blockId: block.id,
      x: xPx,
      y: yPx + spaceBeforePx,
      width: widthPx,
      height: measure.totalHeight - spaceBeforePx,
      fromLine: 0,
      toLine: measure.lines.length,
    } as const;
    composer.region(
      blockRegion({ fragment, kind: HIT_REGION_KINDS.paragraph, context }),
      () => {
        paintParagraphFragment({
          fragment,
          block,
          measure,
          context,
          composer,
          ...(prevParagraph === undefined ? {} : { prevParagraph }),
          ...(nextParagraph === undefined ? {} : { nextParagraph }),
        });
      },
    );
    return;
  }

  if (block.kind === "table" && measure.kind === "table") {
    const fragment = {
      kind: "table",
      blockId: block.id,
      x: xPx,
      y: yPx,
      width: measure.totalWidth,
      height: measure.totalHeight,
      fromRow: 0,
      toRow: block.rows.length,
    } as const;
    composer.region(
      blockRegion({ fragment, kind: HIT_REGION_KINDS.table, context }),
      () => {
        const table = tableFragmentPaint({
          fragment,
          block,
          measure,
          context,
          pageGeometry: undefined,
          paintTextBox: paintTextBoxFragment,
        });
        table.paintFills(composer);
        table.paintCells(composer);
      },
    );
    return;
  }

  if (block.kind === "image" && measure.kind === "image") {
    const fragment = {
      kind: "image",
      blockId: block.id,
      x: xPx,
      y: yPx,
      width: measure.width,
      height: measure.height,
    } as const;
    composer.region(
      blockRegion({ fragment, kind: HIT_REGION_KINDS.image, context }),
      () => {
        composer.push(paintImageFragment(fragment, block, context));
      },
    );
    return;
  }

  if (block.kind === "textBox" && measure.kind === "textBox") {
    const fragment = {
      kind: "textBox",
      blockId: block.id,
      x: xPx,
      y: yPx,
      width: measure.width,
      height: measure.height,
    } as const;
    composer.region(
      storyBlockRegion({ fragment, kind: HIT_REGION_KINDS.textBox, context }),
      () => {
        paintTextBoxFragment({ composer, fragment, block, measure, context });
      },
    );
    return;
  }

  context.unsupported.report({
    construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
    pageIndex: context.pageIndex,
    detail: `${label}: block ${String(block.id)} is a ${block.kind} with a ${measure.kind} measure`,
    item: unsupportedItem(context, block.id),
  });
};

const measuredHeightPx = (measure: Measure): number => {
  switch (measure.kind) {
    case "paragraph":
    case "table":
      return measure.totalHeight;
    case "image":
    case "textBox":
      return measure.height;
    case "sectionBreak":
    case "pageBreak":
    case "columnBreak":
      return 0;
    default:
      measure satisfies never;
      return 0;
  }
};

export type PaintStoryOptions = {
  readonly composer: PageComposer;
  readonly blocks: readonly FlowBlock[];
  readonly measures: readonly Measure[];
  /** Page-absolute origin of the story's own content box. */
  readonly xPx: number;
  readonly yPx: number;
  readonly widthPx: number;
  readonly context: BuildContext;
  readonly label: string;
};

type PaintHeaderFooterStoryOptions = PaintStoryOptions & {
  readonly page: Page;
};

const paintHeaderFooterFloatingImage = ({
  composer,
  run,
  block,
  paragraphYPx,
  page,
  context,
  label,
}: {
  composer: PageComposer;
  run: ImageRun;
  block: ParagraphBlock;
  paragraphYPx: number;
  page: Page;
  context: BuildContext;
  label: string;
}): void => {
  const contentWidth = page.size.w - page.margins.left - page.margins.right;
  const geometry = {
    pageWidth: page.size.w,
    pageHeight: page.size.h,
    marginLeft: page.margins.left,
    marginTop: page.margins.top,
    marginRight: page.margins.right,
    marginBottom: page.margins.bottom,
    ...(page.authoredMargins === undefined
      ? {}
      : { authoredMargins: page.authoredMargins }),
    contentWidth,
    contentHeight: page.size.h - page.margins.top - page.margins.bottom,
  };
  const position = resolveAnchoredImagePosition(
    run,
    paragraphYPx - page.margins.top,
    geometry,
  );
  const fragment = {
    blockId: block.id,
    x: page.margins.left + position.x,
    y: page.margins.top + position.y,
    width: run.width,
    height: run.height,
    ...(run.pmStart === undefined ? {} : { pmStart: run.pmStart }),
    ...(run.pmEnd === undefined ? {} : { pmEnd: run.pmEnd }),
  };
  composer.region(
    storyBlockRegion({ fragment, kind: HIT_REGION_KINDS.image, context }),
    () => {
      composer.push(
        paintImage({
          source: run,
          rect: {
            xPx: fragment.x,
            yPx: fragment.y,
            widthPx: fragment.width,
            heightPx: fragment.height,
          },
          context,
          label: `${label} floating image`,
          item: unsupportedRunItem(context, block, run),
        }),
      );
    },
  );
};

/**
 * A footnote body: every block stacks by its measured height, which is the
 * height the paginator reserved the band from.
 */
export const paintFootnoteBlocks = ({
  composer,
  blocks,
  measures,
  xPx,
  yPx,
  widthPx,
  context,
  label,
}: PaintStoryOptions): void => {
  let cursorYPx = yPx;

  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure === undefined) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.missingBlock,
        pageIndex: context.pageIndex,
        detail: `${label}: block ${String(block.id)} has no measure`,
        item: unsupportedItem(context, block.id),
      });
      continue;
    }
    const prevBlock = blocks[index - 1];
    const nextBlock = blocks[index + 1];
    const nextMeasure = measures[index + 1];
    const spaceBeforePx = noteSpaceBefore(block, measure);
    const blockYPx = cursorYPx;
    const paint: DeferredPaint = (target) => {
      paintStoryBlock({
        composer: target,
        block,
        measure,
        xPx,
        yPx: blockYPx,
        spaceBeforePx,
        widthPx,
        context,
        label,
        ...(prevBlock?.kind === "paragraph"
          ? { prevParagraph: { block: prevBlock, gapPx: spaceBeforePx } }
          : {}),
        ...(nextBlock?.kind === "paragraph" && nextMeasure !== undefined
          ? {
              nextParagraph: {
                block: nextBlock,
                gapPx: noteSpaceBefore(nextBlock, nextMeasure),
              },
            }
          : {}),
      });
    };
    if (block.kind === "textBox" && block.wrapType === "behind") {
      context.behindText.push(paint);
    } else {
      paint(composer);
    }
    cursorYPx += measuredHeightPx(measure);
  }
};

/**
 * The height a header or footer block takes in its story's flow. A floating
 * table, an anchored image and a positioned text box are out of the flow and
 * take none, and neither does a block whose measure does not match it.
 */
const headerFooterFlowHeightPx = (
  block: FlowBlock,
  measure: Measure,
): number => {
  if (block.kind === "paragraph" && measure.kind === "paragraph") {
    return measure.totalHeight;
  }
  if (block.kind === "table" && measure.kind === "table") {
    return block.floating ? 0 : measure.totalHeight;
  }
  if (block.kind === "image" && measure.kind === "image") {
    return isAnchoredImage(block) ? 0 : measure.height;
  }
  if (block.kind === "textBox" && measure.kind === "textBox") {
    return isPositionedHeaderFooterTextBoxBlock(block) ? 0 : measure.height;
  }
  return 0;
};

/** A picture run its paragraph anchors (`wp:anchor`) rather than holds inline. */
const isAnchoredPictureRun = (
  run: ParagraphBlock["runs"][number],
): run is ImageRun =>
  run.kind === "image" &&
  (isFloatingImageRun(run) || run.position !== undefined);

/**
 * The paragraph its measure describes. A header or footer paragraph is measured
 * without the pictures it anchors, so its lines count runs with those left out:
 * read against the whole run list, the text after a picture is off by one.
 */
export const asMeasured = (block: ParagraphBlock): ParagraphBlock => {
  const runs = block.runs.filter((run) => !isAnchoredPictureRun(run));
  return runs.length === block.runs.length || runs.length === 0
    ? block
    : { ...block, runs };
};

/** The page facts the shared placement rules read, at a story's flow origin. */
const storyLayoutInfo = ({
  page,
  xPx,
  yPx,
  widthPx,
}: Pick<
  PaintHeaderFooterStoryOptions,
  "page" | "xPx" | "yPx" | "widthPx"
>): HeaderFooterLayoutInfo => ({
  flowLeft: xPx,
  flowTop: yPx,
  contentWidth: widthPx,
  pageWidth: page.size.w,
  pageHeight: page.size.h,
  margins: page.margins,
});

type PlacedTextBox = {
  readonly block: Extract<FlowBlock, { kind: "textBox" }>;
  readonly measure: Extract<Measure, { kind: "textBox" }>;
  /** Top of the flow at the box, relative to the story's origin. */
  readonly flowY: number;
  readonly paragraphTopById: ReadonlyMap<ParagraphBlock["id"], number>;
};

/** A text box at the place its anchor, or the flow, gives it. */
const paintHeaderFooterTextBox = (
  story: PaintHeaderFooterStoryOptions,
  { block, measure, flowY, paragraphTopById }: PlacedTextBox,
): void => {
  const { left, top } = resolveHeaderFooterTextBoxPosition({
    block,
    measure,
    flowY,
    paragraphTopById,
    layout: storyLayoutInfo(story),
  });
  paintStoryBlock({
    composer: story.composer,
    block,
    measure,
    xPx: story.xPx + left,
    yPx: story.yPx + top,
    widthPx: story.widthPx,
    context: story.context,
    label: story.label,
  });
};

/**
 * The behind-text pictures and text boxes (`wp:anchor` with `behindDoc="1"`) a
 * header or footer story anchors. They are the bottom of the story's layer: the
 * caller paints them before the text of either story.
 */
export const paintHeaderFooterBehindContent = (
  story: PaintHeaderFooterStoryOptions,
): void => {
  const { composer, blocks, measures, yPx, page, context, label } = story;
  const paragraphTopById = new Map<ParagraphBlock["id"], number>();
  let cursorYPx = yPx;
  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure === undefined) {
      continue;
    }
    if (block.kind === "paragraph") {
      paragraphTopById.set(block.id, cursorYPx - yPx);
      for (const run of block.runs) {
        if (isAnchoredPictureRun(run) && run.wrapType === "behind") {
          paintHeaderFooterFloatingImage({
            composer,
            run,
            block,
            paragraphYPx: cursorYPx,
            page,
            context,
            label,
          });
        }
      }
    }
    if (
      block.kind === "textBox" &&
      measure.kind === "textBox" &&
      block.wrapType === "behind"
    ) {
      paintHeaderFooterTextBox(story, {
        block,
        measure,
        flowY: cursorYPx - yPx,
        paragraphTopById,
      });
    }
    cursorYPx += headerFooterFlowHeightPx(block, measure);
  }
};

/**
 * A header or footer story: its text and its in-front pictures, while
 * {@link paintHeaderFooterBehindContent} paints what is behind the text. Blocks
 * out of the flow (a floating table, a positioned text box) contribute no
 * height and paint where their anchor puts them. An anchored image block is
 * reported: a story holds its anchored pictures as runs.
 */
export const paintHeaderFooterBlocks = (
  story: PaintHeaderFooterStoryOptions,
): void => {
  const {
    composer,
    blocks,
    measures,
    xPx,
    yPx,
    widthPx,
    page,
    context,
    label,
  } = story;
  const paragraphTopById = new Map<ParagraphBlock["id"], number>();
  let cursorYPx = yPx;

  const reportOutOfFlow = (detail: string): void => {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.headerFooterContent,
      pageIndex: context.pageIndex,
      detail: `${label}: ${detail}`,
    });
  };

  for (const [index, block] of blocks.entries()) {
    const measure = measures[index];
    if (measure === undefined) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.missingBlock,
        pageIndex: context.pageIndex,
        detail: `${label}: block ${String(block.id)} has no measure`,
        item: unsupportedItem(context, block.id),
      });
      continue;
    }
    const blockYPx = cursorYPx;
    cursorYPx += headerFooterFlowHeightPx(block, measure);

    switch (block.kind) {
      case "paragraph": {
        if (measure.kind !== "paragraph") {
          break;
        }
        paragraphTopById.set(block.id, blockYPx - yPx);
        paintStoryBlock({
          composer,
          block: asMeasured(block),
          measure,
          xPx,
          yPx: blockYPx,
          spaceBeforePx: headerFooterSpaceBefore(block, measure),
          widthPx,
          context,
          label,
        });
        for (const run of block.runs) {
          if (isAnchoredPictureRun(run) && run.wrapType !== "behind") {
            paintHeaderFooterFloatingImage({
              composer,
              run,
              block,
              paragraphYPx: blockYPx,
              page,
              context,
              label,
            });
          }
        }
        continue;
      }
      case "table": {
        if (measure.kind !== "table") {
          break;
        }
        const { left, top } = block.floating
          ? resolveHeaderFooterFloatingTablePosition(
              block.floating,
              measure,
              storyLayoutInfo(story),
              blockYPx - yPx,
            )
          : {
              left: resolveTableInlineOffset({
                table: block,
                frameWidth: widthPx,
                tableWidth: measure.totalWidth,
              }),
              top: blockYPx - yPx,
            };
        paintStoryBlock({
          composer,
          block,
          measure,
          xPx: xPx + left,
          yPx: yPx + top,
          widthPx,
          context,
          label,
        });
        continue;
      }
      case "image": {
        if (measure.kind !== "image") {
          break;
        }
        if (isAnchoredImage(block)) {
          reportOutOfFlow(
            `image ${String(block.id)} is anchored and is not painted`,
          );
          continue;
        }
        paintStoryBlock({
          composer,
          block,
          measure,
          xPx,
          yPx: blockYPx,
          widthPx,
          context,
          label,
        });
        continue;
      }
      case "textBox": {
        if (measure.kind !== "textBox") {
          break;
        }
        if (block.wrapType !== "behind") {
          paintHeaderFooterTextBox(story, {
            block,
            measure,
            flowY: blockYPx - yPx,
            paragraphTopById,
          });
        }
        continue;
      }
      case "pageBreak":
      case "columnBreak":
      case "sectionBreak":
        // A break inside a header or footer paints nothing and reserves
        // nothing: the story is placed on every page, not paginated.
        continue;
      default:
        block satisfies never;
        continue;
    }

    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.measureMismatch,
      pageIndex: context.pageIndex,
      detail: `${label}: block ${String(block.id)} is a ${block.kind} with a ${measure.kind} measure`,
      item: unsupportedItem(context, block.id),
    });
  }
};
