/**
 * The one reader of the page painter's table cell content clip
 * (`cellContentClipPath` in packages/core/src/layout-painter/renderTable.ts),
 * shared by the unit parity tests and the browser specs.
 *
 * It reads a closed grammar, exactly the forms the painter emits, and throws on
 * anything else, so a clip it cannot read never passes for an absent one:
 * `inset(T R B L)`, each length `Npx` or `calc(P% ± Npx)` with `P` 50 or 100.
 */

/** The element's own, untransformed box the inset percentages read. */
export type ClipReferenceBox = {
  readonly width: number;
  readonly height: number;
};

/** The clipped region, in px from the element's own top-left corner. */
export type CellClipRect = {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
};

const NUMBER = String.raw`\d+(?:\.\d+)?(?:e[+-]?\d+)?`;
const LENGTH = String.raw`(?:-?${NUMBER}px|calc\((?:50|100)% [+-] ${NUMBER}px\))`;
const INSET = new RegExp(
  String.raw`^inset\((${LENGTH}) (${LENGTH}) (${LENGTH}) (${LENGTH})\)$`,
  "u",
);
const PLAIN = new RegExp(String.raw`^(-?${NUMBER})px$`, "u");
const CALC = new RegExp(
  String.raw`^calc\((50|100)% ([+-]) (${NUMBER})px\)$`,
  "u",
);

const finite = (value: number, clipPath: string): number => {
  if (!Number.isFinite(value)) {
    throw new TypeError(`Unread cell clip length in ${clipPath}`);
  }
  return value;
};

const lengthPx = (length: string, reference: number, clipPath: string) => {
  const plain = PLAIN.exec(length);
  if (plain) {
    return finite(Number(plain[1]), clipPath);
  }
  const calc = CALC.exec(length);
  if (!calc) {
    throw new TypeError(`Unread cell clip length ${length} in ${clipPath}`);
  }
  const [, percent, sign, px] = calc;
  const offset = finite(Number(px), clipPath);
  return (
    (Number(percent) / 100) * reference + (sign === "-" ? -offset : offset)
  );
};

/** The region `clipPath` keeps of an element of `box`'s size. */
export const readCellClipRect = (
  clipPath: string,
  box: ClipReferenceBox,
): CellClipRect => {
  const lengths = INSET.exec(clipPath);
  if (!lengths) {
    throw new TypeError(`Unread cell clip-path: ${clipPath}`);
  }
  const [, top = "", right = "", bottom = "", left = ""] = lengths;
  return {
    top: lengthPx(top, box.height, clipPath),
    right: box.width - lengthPx(right, box.width, clipPath),
    bottom: box.height - lengthPx(bottom, box.height, clipPath),
    left: lengthPx(left, box.width, clipPath),
  };
};
