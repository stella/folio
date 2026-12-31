const HEX_COLOR_RE = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/iu;
/** Each channel of the page a translucent fill shows. */
const PAGE_CHANNEL = 255;
const BLACK_TEXT_COLOR = "#000000";
const WHITE_TEXT_COLOR = "#FFFFFF";
const BLACK_LUMINANCE = 0;
const WHITE_LUMINANCE = 1;
const CONTRAST_OFFSET = 0.05;

export const AUTHORED_BACKGROUND_COLOR_VAR = "--doc-authored-background-color";
const DARK_BACKGROUND_IMAGE_VAR = "--doc-dark-background-image";
export const AUTHORED_TEXT_COLOR_VAR = "--doc-run-color";

/** Paint a document text color and expose it to the dark-mode color transform. */
export const setAuthoredTextColor = (
  style: CSSStyleDeclaration,
  color: string,
): void => {
  style.color = color;
  style.setProperty(AUTHORED_TEXT_COLOR_VAR, color);
};

/**
 * Paint an OOXML background and retain its authored color for dark-mode adaptation.
 * The custom property is presentation-only; serialization still uses the model value.
 */
export const setAuthoredBackgroundColor = (
  style: CSSStyleDeclaration,
  color: string,
): void => {
  style.backgroundColor = color;
  style.setProperty(AUTHORED_BACKGROUND_COLOR_VAR, color);
};

/**
 * Paint an OOXML gradient and expose what dark mode paints instead: the same
 * gradient with each stop adapted as a solid background is in `editor.css`.
 */
export const setAuthoredBackgroundGradient = (
  style: CSSStyleDeclaration,
  gradientOf: (paintColor: (color: string) => string) => string,
): void => {
  style.backgroundImage = gradientOf((color) => color);
  style.setProperty(
    DARK_BACKGROUND_IMAGE_VAR,
    gradientOf(
      (color) =>
        `oklch(from ${color} clamp(0, 1.22 - 0.95 * l, 1) calc(c * 0.6) h)`,
    ),
  );
};

/** The RGB channels a hex color shows over the page, or undefined for another color. */
function channelsOverPage(color: string): number[] | undefined {
  const [, hex, alphaHex] = HEX_COLOR_RE.exec(color.trim()) ?? [];
  if (hex === undefined) {
    return undefined;
  }
  const alpha =
    alphaHex === undefined ? 1 : Number.parseInt(alphaHex, 16) / 255;
  return [0, 2, 4].map(
    (offset) =>
      alpha * Number.parseInt(hex.slice(offset, offset + 2), 16) +
      (1 - alpha) * PAGE_CHANNEL,
  );
}

function relativeLuminance(channels: readonly number[]): number | null {
  const [red, green, blue] = channels.map((channel) => {
    const value = channel / 255;
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4;
  });
  if (red === undefined || green === undefined || blue === undefined) {
    return null;
  }

  return 0.2126 * red + 0.7152 * green + 0.0722 * blue;
}

function contrastRatio(luminanceA: number, luminanceB: number): number {
  const lighter = Math.max(luminanceA, luminanceB);
  const darker = Math.min(luminanceA, luminanceB);
  return (lighter + CONTRAST_OFFSET) / (darker + CONTRAST_OFFSET);
}

/**
 * The color automatic text takes on a background: one color, or the stops of
 * a gradient, which count as their mean. Undefined without a background, or
 * when one of its colors is not plain hex, so the text keeps its own color.
 */
export function getAutomaticTextColorForBackground(
  background: string | readonly string[] | undefined,
): string | undefined {
  const colors = typeof background === "string" ? [background] : background;
  if (colors === undefined || colors.length === 0) {
    return undefined;
  }

  const mean = [0, 0, 0];
  for (const color of colors) {
    const channels = channelsOverPage(color);
    if (channels === undefined) {
      return undefined;
    }
    for (const [index, channel] of channels.entries()) {
      mean[index] = (mean[index] ?? 0) + channel / colors.length;
    }
  }
  const luminance = relativeLuminance(mean);
  if (luminance === null) {
    return undefined;
  }

  const blackContrast = contrastRatio(luminance, BLACK_LUMINANCE);
  const whiteContrast = contrastRatio(luminance, WHITE_LUMINANCE);
  return blackContrast >= whiteContrast ? BLACK_TEXT_COLOR : WHITE_TEXT_COLOR;
}
