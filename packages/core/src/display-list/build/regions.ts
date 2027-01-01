/**
 * Building a page's primitives and the regions over them in one walk.
 *
 * A hit region is a box a click can land in, and every one of them is something
 * the producer already knows while it paints: this is a line, these are its
 * runs, that cell is at row 2 column 3. Deriving them afterwards would mean a
 * second walk over the same layout, which is the second implementation this
 * whole design exists to avoid; a region is instead opened around the painting
 * that fills it.
 *
 * A region owns a contiguous slice of the page's primitives, because the
 * producer emits a line's background, its glyphs and its decorations together.
 * That is what lets the tree index into the paint list rather than copy it.
 */

import {
  intersectBands,
  type VisibleBand,
} from "../../layout-engine/measure/tableVisibleBand";
import type { BlockId } from "../../layout-engine/types";
import type {
  DisplayHitRegion,
  DisplayHitRegionKind,
  DisplayHitRegionModel,
  DisplayLink,
  DisplayPrimitive,
  DisplayRect,
  DisplayStoryRef,
} from "../types";

export type RegionDescriptor = {
  readonly kind: DisplayHitRegionKind;
  readonly rect: DisplayRect;
  readonly model?: DisplayHitRegionModel;
};

export type PageComposer = {
  /** Append primitives to the page, in paint order. */
  readonly push: (primitives: readonly DisplayPrimitive[]) => void;
  /**
   * Everything `paint` appends belongs to this region. Regions opened inside
   * `paint` become its children, so the tree is the nesting of the walk.
   */
  readonly region: (descriptor: RegionDescriptor, paint: () => void) => void;
  readonly primitives: () => readonly DisplayPrimitive[];
  readonly regions: () => readonly DisplayHitRegion[];
  /**
   * Append what `painted` composed as if it had been painted here: its
   * primitives after this one's, its regions under the open region, cut to
   * what `band` shows of them.
   */
  readonly adopt: (painted: PageComposer, band: VisibleBand) => void;
};

/** A paint held back for its place in the paint order. */
export type DeferredPaint = (composer: PageComposer) => void;

type AdoptedRegionOptions = {
  readonly region: DisplayHitRegion;
  readonly offset: number;
  readonly band: VisibleBand;
};

const adoptedRegion = ({
  region,
  offset,
  band,
}: AdoptedRegionOptions): DisplayHitRegion => {
  const { yPx, heightPx } = region.rect;
  const shown = intersectBands({ top: yPx, bottom: yPx + heightPx }, band);
  const isCut = shown.top > yPx || shown.bottom < yPx + heightPx;
  return {
    ...region,
    rect: isCut
      ? { ...region.rect, yPx: shown.top, heightPx: shown.bottom - shown.top }
      : region.rect,
    from: region.from + offset,
    to: region.to + offset,
    children: region.children.map((child) =>
      adoptedRegion({ region: child, offset, band }),
    ),
  };
};

type OpenRegion = {
  readonly descriptor: RegionDescriptor;
  readonly from: number;
  readonly children: DisplayHitRegion[];
};

export const createPageComposer = (): PageComposer => {
  const primitives: DisplayPrimitive[] = [];
  const roots: DisplayHitRegion[] = [];
  const open: OpenRegion[] = [];

  const push = (added: readonly DisplayPrimitive[]): void => {
    primitives.push(...added);
  };

  const region = (descriptor: RegionDescriptor, paint: () => void): void => {
    const entry: OpenRegion = {
      descriptor,
      from: primitives.length,
      children: [],
    };
    open.push(entry);
    try {
      paint();
    } finally {
      open.pop();
    }
    const closed: DisplayHitRegion = {
      kind: descriptor.kind,
      rect: descriptor.rect,
      from: entry.from,
      to: primitives.length,
      children: entry.children,
      ...(descriptor.model === undefined ? {} : { model: descriptor.model }),
    };
    // A region that painted nothing and contains nothing still bounds a click:
    // an empty line is where a caret goes when a paragraph has no text.
    (open.at(-1)?.children ?? roots).push(closed);
  };

  const adopt = (painted: PageComposer, band: VisibleBand): void => {
    const offset = primitives.length;
    for (const primitive of painted.primitives()) primitives.push(primitive);
    (open.at(-1)?.children ?? roots).push(
      ...painted
        .regions()
        .map((adopted) => adoptedRegion({ region: adopted, offset, band })),
    );
  };

  return {
    push,
    region,
    primitives: () => primitives,
    regions: () => roots,
    adopt,
  };
};

/** A band that cuts nothing. */
const UNCUT: VisibleBand = {
  top: Number.NEGATIVE_INFINITY,
  bottom: Number.POSITIVE_INFINITY,
};

type PaintOverBehindTextOptions = {
  readonly composer: PageComposer;
  readonly context: {
    readonly behindText: DeferredPaint[];
    readonly links: DisplayLink[];
  };
  /** Paints the content, and leaves what goes behind it in `behindText`. */
  readonly paint: DeferredPaint;
};

/** Paint content over the text boxes it holds behind its text and shading. */
export const paintOverBehindText = ({
  composer,
  context: { behindText, links },
  paint,
}: PaintOverBehindTextOptions): void => {
  const outer = behindText.length;
  const firstLink = links.length;
  const content = createPageComposer();
  paint(content);
  const contentLinks = links.splice(firstLink);
  for (const paintBehind of behindText.splice(outer)) paintBehind(composer);
  // The later of two links that overlap takes the click.
  for (const link of contentLinks) links.push(link);
  composer.adopt(content, UNCUT);
};

/**
 * The region a whole block occupies, wherever it is painted.
 *
 * A body fragment, a picture inside a header, a text box inside a cell: each is
 * one block at one place, and a surface asks the same questions of all of them.
 * Taking the box and the range from the same fragment the painting uses is what
 * keeps the answer the one that was drawn.
 */
type BlockRegionOptions = {
  readonly fragment: {
    readonly blockId: BlockId;
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
    readonly pmStart?: number;
    readonly pmEnd?: number;
  };
  readonly kind: DisplayHitRegionKind;
  readonly context: { readonly story: DisplayStoryRef };
};

export const blockRegion = ({
  fragment,
  kind,
  context,
}: BlockRegionOptions): RegionDescriptor => ({
  kind,
  rect: {
    xPx: fragment.x,
    yPx: fragment.y,
    widthPx: fragment.width,
    heightPx: fragment.height,
  },
  model: {
    blockId: String(fragment.blockId),
    ...(fragment.pmStart === undefined || fragment.pmEnd === undefined
      ? {}
      : {
          pmRange: {
            start: fragment.pmStart,
            end: fragment.pmEnd,
            story: context.story,
          },
        }),
  },
});

/**
 * A block region that names its story itself, for a story's positioned text
 * box or anchored picture: either can paint outside the story's slot region.
 */
export const storyBlockRegion = (
  options: BlockRegionOptions,
): RegionDescriptor => {
  const region = blockRegion(options);
  return {
    ...region,
    model: { ...region.model, story: options.context.story },
  };
};
