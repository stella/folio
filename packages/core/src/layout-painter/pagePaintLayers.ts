/**
 * The paint layers of one page, back to front, for every page painter.
 *
 * The header and footer (`w:hdr`, `w:ftr`, ECMA-376 17.10) are one layer under
 * the main document: a picture they anchor is ordered by its own `behindDoc`
 * against the header and footer text only, and the body's text, shading,
 * pictures and note band all paint over the layer. The page painter that walks
 * the layout and the display list producer both paint in this order, so the
 * two cannot come to stack a page differently.
 */
const LAYERS_BACK_TO_FRONT = [
  "background",
  "backBorder",
  "watermark",
  "headerFooter",
  "body",
  "frontBorder",
] as const;

/**
 * - `background` — The paper colour.
 * - `backBorder` — A `w:pgBorders` border with `w:zOrder="back"`.
 * - `headerFooter` — Header and footer behind-text pictures, then their text and the rest.
 * - `body` — The main document: its behind-text pictures, text, in-front pictures,
 *   column separators and note band.
 * - `frontBorder` — A `w:pgBorders` border with `w:zOrder="front"` (the default).
 */
export type PagePaintLayer = (typeof LAYERS_BACK_TO_FRONT)[number];

export const PAGE_PAINT_LAYERS: readonly PagePaintLayer[] =
  LAYERS_BACK_TO_FRONT;

type LayerOtherThanBody = Exclude<PagePaintLayer, "body">;

const isOtherThanBody = (layer: PagePaintLayer): layer is LayerOtherThanBody =>
  layer !== "body";

const BODY_RANK = PAGE_PAINT_LAYERS.indexOf("body");

/** The layers painted before the main document, back to front. */
export const PAGE_LAYERS_UNDER_BODY: readonly LayerOtherThanBody[] =
  PAGE_PAINT_LAYERS.slice(0, BODY_RANK).filter(isOtherThanBody);

/** The layers painted after the main document, back to front. */
export const PAGE_LAYERS_OVER_BODY: readonly LayerOtherThanBody[] =
  PAGE_PAINT_LAYERS.slice(BODY_RANK + 1).filter(isOtherThanBody);

/** The page child attribute (`data-page-layer`) naming the layer it paints. */
const PAGE_LAYER_DATA_KEY = "pageLayer";

const hasDataset = (child: Element): child is HTMLElement => "dataset" in child;

/** A page child's layer rank, or -1 when it names no layer. */
const layerRankOf = (child: Element): number => {
  const layer = hasDataset(child)
    ? child.dataset[PAGE_LAYER_DATA_KEY]
    : undefined;
  return PAGE_PAINT_LAYERS.findIndex((candidate) => candidate === layer);
};

/** Append each layer's elements to a fresh page element, back to front. */
export function appendPageLayers(
  pageEl: HTMLElement,
  elementsByLayer: Partial<Record<PagePaintLayer, readonly HTMLElement[]>>,
): void {
  for (const layer of PAGE_PAINT_LAYERS) {
    for (const element of elementsByLayer[layer] ?? []) {
      element.dataset[PAGE_LAYER_DATA_KEY] = layer;
      pageEl.append(element);
    }
  }
}

/**
 * Put one layer element back into a painted page: after every child of its own
 * or an earlier layer, before the first child of a later one. Children that
 * name no layer (a font style sheet, a margin guide) are not ordered by it.
 */
export function insertPageLayer(
  pageEl: HTMLElement,
  layer: PagePaintLayer,
  element: HTMLElement,
): void {
  element.dataset[PAGE_LAYER_DATA_KEY] = layer;
  const rank = PAGE_PAINT_LAYERS.indexOf(layer);
  const next = Array.from(pageEl.children).find(
    (child) => child !== element && layerRankOf(child) > rank,
  );
  pageEl.insertBefore(element, next ?? null);
}
