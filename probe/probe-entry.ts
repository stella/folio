import {
  canvasFontSize,
  forgetCanvasSizes,
  learnCanvasSizes,
} from "../packages/core/src/layout-engine/measure/canvasFontSize";

const TEXT =
  "The Parties agree that this Agreement shall be governed by and construed in accordance with the laws of the place.";
const SIZES = [8, 9, 10, 10.5, 11, 11.5, 12, 14];
const FONTS = ["Arial", "Times New Roman", "Calibri", "Segoe UI"];

const read = () => {
  forgetCanvasSizes();
  const cuts = learnCanvasSizes();
  const canvas = document.createElement("canvas").getContext("2d");
  if (canvas === null) throw new Error("no canvas");
  const widthOf = (px: number, family: string) => {
    canvas.font = `${String(px)}px "${family}"`;
    return canvas.measureText(TEXT).width;
  };
  const rows = FONTS.flatMap((family) =>
    SIZES.map((pt) => {
      const px = (pt * 96) / 72;
      const span = document.createElement("span");
      span.style.cssText = `position:absolute;white-space:pre;font:${String(px)}px "${family}"`;
      span.textContent = TEXT;
      document.body.append(span);
      const painted = span.getBoundingClientRect().width;
      span.remove();
      const raw = widthOf(px, family);
      const { sizePx, scale } = canvasFontSize(px);
      const folio = widthOf(sizePx, family) * scale;
      const linear = (widthOf(1000, family) * px) / 1000;
      return { painted, raw, folio, linear };
    }),
  );
  const worst = (pick: (row: (typeof rows)[number]) => number) =>
    Math.max(...rows.map((row) => Math.abs(pick(row)))).toFixed(3);
  return {
    ratio: devicePixelRatio,
    folioScales: cuts,
    rawWhole: rows.filter(({ raw }) => Number.isInteger(raw)).length,
    paintedWhole: rows.filter(({ painted }) => Number.isInteger(painted)).length,
    of: rows.length,
    folioToPainted: worst(({ folio, painted }) => folio - painted),
    rawToPainted: worst(({ raw, painted }) => raw - painted),
    folioToLinear: worst(({ folio, linear }) => folio - linear),
    paintedToLinear: worst(({ painted, linear }) => painted - linear),
  };
};
Object.assign(globalThis, { readCanvas: read });
