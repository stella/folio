/**
 * Text-box fragments → primitives: fill, outline, then the inner block story.
 *
 * The box's own content flow is `layoutTextBoxContent`, the same helper the
 * measurer used, so the paragraphs land where their heights were reserved.
 */

import { nestedTableMeasure } from "../../layout-engine/measure/tableFragmentRows";
import { layoutTextBoxContent } from "../../layout-engine/measure/textBoxParagraphLayout";
import type {
  TextBoxBlock,
  TextBoxFragment,
  TextBoxMeasure,
} from "../../layout-engine/types";
import { presetDashForOutlineAttr } from "../../types/documentEnumValues";
import {
  hasHorizontalFlip,
  hasVerticalFlip,
  parseRotationDegrees,
} from "../../utils/rotationBoundingBox";
import { HIT_REGION_KINDS } from "../primitives";
import type { DisplayPrimitive } from "../types";
import {
  UNSUPPORTED_CONSTRUCT,
  UNSUPPORTED_ITEM_PARTS,
} from "../unsupportedConstructs";
import type { BuildContext } from "./buildContext";
import { parseDisplayColor } from "./colors";
import { paintParagraphFragment } from "./paragraphPrimitives";
import {
  blockRegion,
  createPageComposer,
  type PageComposer,
  paintOverBehindText,
} from "./regions";
import { resolveOutlineStroke } from "./strokes";
import { paintTableBlock } from "./tablePrimitives";
import { unsupportedItem } from "./unsupported";

export type TextBoxPaintOptions = {
  readonly composer: PageComposer;
  readonly fragment: TextBoxFragment;
  readonly block: TextBoxBlock;
  readonly measure: TextBoxMeasure;
  readonly context: BuildContext;
};

type TextBoxVerticalAlignResolution =
  | { readonly kind: "aligned"; readonly offsetPx: number }
  | {
      readonly kind: "unsupported";
      readonly anchor: "distributed" | "justified";
    };

type ResolveTextBoxVerticalAlignOptions = {
  readonly verticalAlign: TextBoxBlock["verticalAlign"];
  readonly innerHeightPx: number;
  readonly contentHeightPx: number;
};

const resolveTextBoxVerticalAlign = ({
  verticalAlign,
  innerHeightPx,
  contentHeightPx,
}: ResolveTextBoxVerticalAlignOptions): TextBoxVerticalAlignResolution => {
  const extraHeightPx = Math.max(0, innerHeightPx - contentHeightPx);
  switch (verticalAlign) {
    case undefined:
    case "top":
      return { kind: "aligned", offsetPx: 0 };
    case "middle":
      return { kind: "aligned", offsetPx: extraHeightPx / 2 };
    case "bottom":
      return { kind: "aligned", offsetPx: extraHeightPx };
    case "distributed":
    case "justified":
      return { kind: "unsupported", anchor: verticalAlign };
    default:
      verticalAlign satisfies never;
      return { kind: "aligned", offsetPx: 0 };
  }
};

export const paintTextBoxFragment = ({
  composer,
  fragment,
  block,
  measure,
  context,
}: TextBoxPaintOptions): void => {
  const rotation = parseRotationDegrees(block.transform);
  const flipH = hasHorizontalFlip(block.transform);
  const flipV = hasVerticalFlip(block.transform);
  if (rotation === 0 && !flipH && !flipV) {
    paintUnrotatedTextBoxFragment({
      composer,
      fragment,
      block,
      measure,
      context,
    });
    return;
  }

  const inner = createPageComposer();
  paintUnrotatedTextBoxFragment({
    composer: inner,
    fragment,
    block,
    measure,
    context: context.footnoteTextBand
      ? { ...context, footnoteTextBand: undefined }
      : context,
  });
  composer.push([
    {
      kind: "rotateGroup",
      degrees: rotation,
      originXPx: fragment.x + fragment.width / 2,
      originYPx: fragment.y + fragment.height / 2,
      ...(flipH ? { scaleX: -1 } : {}),
      ...(flipV ? { scaleY: -1 } : {}),
      children: inner.primitives(),
      regions: inner.regions(),
    },
  ]);
};

const paintUnrotatedTextBoxFragment = ({
  composer,
  fragment,
  block,
  measure,
  context,
}: TextBoxPaintOptions): void => {
  const primitives: DisplayPrimitive[] = [];
  const box = {
    xPx: fragment.x,
    yPx: fragment.y,
    widthPx: fragment.width,
    heightPx: fragment.height,
  };

  if (block.fillColor) {
    const fill = parseDisplayColor(block.fillColor);
    if (fill) {
      primitives.push({ kind: "rect", rect: box, fill });
    } else {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `text box fill ${block.fillColor}`,
        item: unsupportedItem(
          context,
          block.id,
          UNSUPPORTED_ITEM_PARTS.textBoxFill,
        ),
      });
    }
  } else if (block.fillGradient) {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.textBoxGradientFill,
      pageIndex: context.pageIndex,
      detail: "text box gradient fill",
      item: unsupportedItem(
        context,
        block.id,
        UNSUPPORTED_ITEM_PARTS.textBoxFill,
      ),
    });
  }

  let outlineWidthPx = 0;
  // `outlineStyle` is the node's own vocabulary: preset dashes, two CSS
  // aliases, and the explicit no-outline sentinel. Resolve it to a dash once,
  // here, rather than matching its spelling against a border table.
  const outlineDash = presetDashForOutlineAttr(block.outlineStyle) ?? "solid";
  if (
    block.outlineWidth !== undefined &&
    block.outlineWidth > 0 &&
    outlineDash !== "none"
  ) {
    const { stroke, unresolvedColor } = resolveOutlineStroke({
      width: block.outlineWidth,
      dash: outlineDash,
      color: block.outlineColor ?? "#000000",
    });
    if (unresolvedColor !== undefined) {
      context.unsupported.report({
        construct: UNSUPPORTED_CONSTRUCT.unresolvedColor,
        pageIndex: context.pageIndex,
        detail: `text box outline ${unresolvedColor}`,
        item: unsupportedItem(
          context,
          block.id,
          UNSUPPORTED_ITEM_PARTS.textBoxOutline,
        ),
      });
    }
    if (stroke) {
      outlineWidthPx = stroke.thicknessPx;
      // `box-sizing: border-box`: the outline paints inside the authored box.
      const inset = stroke.thicknessPx / 2;
      primitives.push({
        kind: "rect",
        rect: {
          xPx: box.xPx + inset,
          yPx: box.yPx + inset,
          widthPx: Math.max(0, box.widthPx - stroke.thicknessPx),
          heightPx: Math.max(0, box.heightPx - stroke.thicknessPx),
        },
        stroke,
      });
    }
  }

  const paintsFrame = primitives.some(
    (primitive) =>
      primitive.kind === "rect" &&
      ((primitive.fill?.a ?? 0) > 0 || (primitive.stroke?.color.a ?? 0) > 0),
  );
  if (measure.cornerRadius > 0 && paintsFrame) {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.textBoxRoundedCorners,
      pageIndex: context.pageIndex,
      detail: "rounded text box corners paint square",
    });
  }

  const margins = measure.contentInsets;
  // The measurer wrapped against `width - margins`, ignoring the outline, so
  // paint must use the same width or the text would rewrap.
  const innerWidthPx = fragment.width - margins.left - margins.right;
  const innerHeightPx =
    box.heightPx - outlineWidthPx * 2 - margins.top - margins.bottom;
  const layout = layoutTextBoxContent(block.content, measure.innerMeasures);
  const verticalAlignment = resolveTextBoxVerticalAlign({
    verticalAlign: block.verticalAlign,
    innerHeightPx,
    contentHeightPx: layout.totalHeight,
  });
  if (verticalAlignment.kind === "unsupported") {
    context.unsupported.report({
      construct: UNSUPPORTED_CONSTRUCT.textBoxVerticalAlign,
      pageIndex: context.pageIndex,
      detail: `text box anchor ${verticalAlignment.anchor} paints from the top`,
    });
  }
  const verticalOffsetPx =
    verticalAlignment.kind === "aligned" ? verticalAlignment.offsetPx : 0;

  let cursorYPx = box.yPx + outlineWidthPx + margins.top + verticalOffsetPx;
  composer.push(primitives);
  const paintContent = (content: PageComposer): void => {
    for (let index = 0; index < block.content.length; index += 1) {
      const contentBlock = block.content[index];
      const contentMeasure = measure.innerMeasures[index];
      const placement = layout.placements[index];
      if (!contentBlock || !contentMeasure || !placement) {
        continue;
      }
      cursorYPx += placement.leadingSpacing;

      if (
        contentBlock.kind === "paragraph" &&
        contentMeasure.kind === "paragraph"
      ) {
        const previous = block.content[index - 1];
        const next = block.content[index + 1];
        const nextPlacement = layout.placements[index + 1];
        const contentFragment = {
          kind: "paragraph",
          blockId: contentBlock.id,
          x: box.xPx + outlineWidthPx + margins.left,
          y: cursorYPx,
          width: innerWidthPx,
          height: placement.contentHeight,
          fromLine: 0,
          toLine: contentMeasure.lines.length,
        } as const;
        content.region(
          blockRegion({
            fragment: contentFragment,
            kind: HIT_REGION_KINDS.paragraph,
            context,
          }),
          () => {
            paintParagraphFragment({
              composer: content,
              fragment: contentFragment,
              block: contentBlock,
              measure: contentMeasure,
              context,
              inlinePictureViewport: {
                left: contentFragment.x,
                right: contentFragment.x + contentFragment.width,
              },
              ...(previous?.kind === "paragraph"
                ? {
                    prevParagraph: {
                      block: previous,
                      gapPx: placement.leadingSpacing,
                    },
                  }
                : {}),
              ...(next?.kind === "paragraph"
                ? {
                    nextParagraph: {
                      block: next,
                      ...(nextPlacement !== undefined
                        ? { gapPx: nextPlacement.leadingSpacing }
                        : {}),
                    },
                  }
                : {}),
            });
          },
        );
      } else if (
        contentBlock.kind === "table" &&
        contentMeasure.kind === "table"
      ) {
        const contentFragment = {
          blockId: contentBlock.id,
          x: box.xPx + outlineWidthPx + margins.left,
          y: cursorYPx,
          width: contentMeasure.totalWidth,
          height: contentMeasure.totalHeight,
        };
        content.region(
          blockRegion({
            fragment: contentFragment,
            kind: HIT_REGION_KINDS.table,
            context,
          }),
          () => {
            paintTableBlock({
              composer: content,
              block: contentBlock,
              measure: nestedTableMeasure({
                block: contentBlock,
                measure: contentMeasure,
                opening: undefined,
              }),
              xPx: contentFragment.x,
              yPx: contentFragment.y,
              context,
              paintTextBox: paintTextBoxFragment,
            });
          },
        );
      } else {
        context.unsupported.report({
          construct: UNSUPPORTED_CONSTRUCT.fragmentKind,
          pageIndex: context.pageIndex,
          detail: `text box content of kind ${contentBlock.kind} is not painted`,
          item: unsupportedItem(context, contentBlock.id),
        });
      }

      cursorYPx += placement.contentHeight;
    }
  };
  paintOverBehindText({ composer, context, paint: paintContent });
};
