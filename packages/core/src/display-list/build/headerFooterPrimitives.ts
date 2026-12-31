/**
 * Where a header or footer story sits on the page.
 *
 * The painter wraps each story in a box it also uses as a hover and
 * double-click target, and that box's height is deliberately not the story's
 * visual extent (`renderPage.ts`, `interactiveHeaderHeight`). None of that is
 * paint, so none of it is here: what remains is the origin the story's first
 * in-flow line paints at, which is `headerDistance` below the page top and
 * `footerDistance` plus the story's own flow height above the page bottom.
 *
 * The painter clips a story only when it already fits its box, so the clip
 * never removes a glyph and no `clipGroup` is emitted for it.
 */

import type { HeaderFooterContent, Page } from "../../layout-engine/types";
import { HIT_REGION_KINDS } from "../primitives";
import type { DisplayStoryRef } from "../types";
import type { BuildContext } from "./buildContext";
import { type PageComposer, paintOverBehindText } from "./regions";
import {
  paintHeaderFooterBehindContent,
  paintHeaderFooterBlocks,
} from "./storyPrimitives";

/** `renderPage.ts`: the fallback when neither the caller nor `w:pgMar` states one. */
const DEFAULT_DISTANCE_PX = 48;

export type HeaderFooterSection = "header" | "footer";

/** One story the page selected, with the distance that places it. */
export type HeaderFooterLayerStory = {
  readonly section: HeaderFooterSection;
  readonly content: HeaderFooterContent;
  /** Overrides `w:pgMar`'s `w:header` / `w:footer` for this page. */
  readonly distancePx?: number;
};

export type HeaderFooterLayerOptions = {
  readonly composer: PageComposer;
  readonly page: Page;
  /** The header first, then the footer: the order their text paints in. */
  readonly stories: readonly HeaderFooterLayerStory[];
  readonly context: BuildContext;
};

/** Where one story's flow starts, and the context its blocks paint with. */
type PlacedStory = {
  readonly section: HeaderFooterSection;
  readonly content: HeaderFooterContent;
  readonly story: DisplayStoryRef;
  readonly xPx: number;
  readonly yPx: number;
  readonly widthPx: number;
  readonly context: BuildContext;
  readonly label: string;
};

const placeStory = (
  page: Page,
  { section, content, distancePx }: HeaderFooterLayerStory,
  context: BuildContext,
): PlacedStory => {
  const distance =
    distancePx ??
    (section === "header" ? page.margins.header : page.margins.footer) ??
    DEFAULT_DISTANCE_PX;
  const story: DisplayStoryRef = { kind: section, rId: content.rId ?? null };
  return {
    section,
    content,
    story,
    xPx: page.margins.left,
    yPx:
      section === "header" ? distance : page.size.h - distance - content.height,
    widthPx: page.size.w - page.margins.left - page.margins.right,
    context: {
      ...context,
      story,
      inlinePictureViewport: { left: 0, right: page.size.w },
    },
    label: content.rId === undefined ? section : `${section} ${content.rId}`,
  };
};

/**
 * The header and footer of one page, painted as a single layer under the main
 * document. Within the layer a picture or text box keeps its own `behindDoc` order against
 * the story text: what either story anchors behind its text first, then each
 * story's text with its in-front pictures. Against the main document the whole
 * layer is behind: the caller paints it before the body's behind-text
 * pictures, so body text, shading and pictures cover any part of a header or
 * footer they overlap.
 */
export const paintHeaderFooterLayer = ({
  composer,
  page,
  stories,
  context,
}: HeaderFooterLayerOptions): void => {
  const placed = stories
    .filter(({ content }) => content.blocks.length > 0)
    .map((story) => placeStory(page, story, context));

  for (const story of placed) {
    paintHeaderFooterBehindContent({
      composer,
      blocks: story.content.blocks,
      measures: story.content.measures,
      xPx: story.xPx,
      yPx: story.yPx,
      widthPx: story.widthPx,
      page,
      context: story.context,
      label: story.label,
    });
  }

  for (const story of placed) {
    // The slot's own box, which is what a double-click enters: the story it
    // belongs to is the part the page selected, not the slot's name, because
    // two sections can share one part and a document can hold many.
    composer.region(
      {
        kind:
          story.section === "header"
            ? HIT_REGION_KINDS.headerSlot
            : HIT_REGION_KINDS.footerSlot,
        rect: {
          xPx: story.xPx,
          yPx: story.yPx,
          widthPx: story.widthPx,
          heightPx: story.content.height,
        },
        model: { story: story.story },
      },
      () => {
        paintOverBehindText({
          composer,
          context: story.context,
          paint: (content) => {
            paintHeaderFooterBlocks({
              composer: content,
              blocks: story.content.blocks,
              measures: story.content.measures,
              xPx: story.xPx,
              yPx: story.yPx,
              widthPx: story.widthPx,
              page,
              context: story.context,
              label: story.label,
            });
          },
        });
      },
    );
  }
};
