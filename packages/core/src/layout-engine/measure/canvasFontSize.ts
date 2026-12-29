/** Hundredths of a pixel, the finest font size a Chromium canvas keeps. */
const STEPS_PER_PX = 100;

/** Whether `steps` hundredths of a pixel come back whole from its arithmetic. */
const survives = (steps: number): boolean =>
  Math.trunc(Math.fround(Math.fround(steps / STEPS_PER_PX) * STEPS_PER_PX)) ===
  steps;

type CanvasFontSize = {
  /** The size to ask the canvas for. */
  readonly sizePx: number;
  /** What a width measured at `sizePx` is multiplied by. */
  readonly scale: number;
};

/** What asks a canvas whether it cuts sizes: any text, wide enough to tell. */
export const CANVAS_PROBE_TEXT = "Hamburgefonstiv 0123456789";
/** Above any minimum font size a person sets in the browser. */
const PROBE_PX = 100;

/** Sizes at which a font has no width in whole pixels but by rounding. */
const UNEVEN_PX = [33.37, 47.73, 71.19] as const;

type ProbedCanvas = Pick<CanvasRenderingContext2D, "font" | "measureText">;

/**
 * Whether the canvas measures 100.009px as 100px, and 200px as more than that.
 * One that rounds each letter to whole pixels does so for the page too: there
 * the width it states is the painted one, and nothing is to be scaled.
 */
const cutsSizes = (canvas: ProbedCanvas): boolean => {
  const widthAt = (px: number): number => {
    canvas.font = `${px}px serif`;
    return canvas.measureText(CANVAS_PROBE_TEXT).width;
  };
  const whole = widthAt(PROBE_PX);
  const above = widthAt(PROBE_PX + 0.009);
  const twice = widthAt(PROBE_PX * 2);
  const uneven = UNEVEN_PX.map(widthAt);
  return (
    above === whole && twice > whole * 1.5 && !uneven.every(Number.isInteger)
  );
};

const pageCanvas = (): ProbedCanvas | null =>
  typeof document === "undefined"
    ? null
    : document.createElement("canvas").getContext("2d");

/** What this browser's canvas does; it does not change while a page lives. */
let isCutting: boolean | undefined;

/** Asks `canvas` what it does with sizes: the page's own where none is given. */
export const learnCanvasSizes = (
  canvas: ProbedCanvas | null = pageCanvas(),
): boolean => {
  // Without a page there is no canvas to ask, and none that cuts.
  if (canvas === null) return false;
  isCutting = cutsSizes(canvas);
  return isCutting;
};

/** Asks the canvas again next time. For tests that replace it. */
export const forgetCanvasSizes = (): void => {
  isCutting = undefined;
};

/** Far above the largest font a document can state (1638pt). */
const LARGEST_PX = 10_000;

/**
 * The size to measure text of `exactPx` at. Chromium cuts a font size to
 * hundredths of a pixel in single precision, so 11pt (14.6667px) measures as
 * 14.66px and a line that just fits holds a word too many. Two neighbouring
 * hundredths can also share one font, whichever was asked for first. In such a
 * browser the size returned is the nearest one below that it keeps as it is; the
 * scale brings its widths back to the exact size.
 */
export const canvasFontSize = (exactPx: number): CanvasFontSize => {
  if (!(isCutting ?? learnCanvasSizes()) || !(exactPx <= LARGEST_PX))
    return { sizePx: exactPx, scale: 1 };
  // Sizes a float states a hair under a whole hundredth still are that one.
  let steps = Math.floor(exactPx * STEPS_PER_PX + 1e-6);
  while (steps > 1 && !(survives(steps) && survives(steps + 1))) steps -= 1;
  if (steps < 1) return { sizePx: exactPx, scale: 1 };
  const sizePx = steps / STEPS_PER_PX;
  return { sizePx, scale: exactPx / sizePx };
};
