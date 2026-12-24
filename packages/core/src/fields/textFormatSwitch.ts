/** Apply ECMA-376 general text-casing switches (`\* UPPER`, `LOWER`, `FIRSTCAP`, `CAPS`). */
export function applyTextFormatSwitch(
  value: string,
  format: string | undefined,
): string {
  if (!format) return value;
  switch (format.toUpperCase()) {
    case "UPPER":
      return value.toUpperCase();
    case "LOWER":
      return value.toLowerCase();
    case "FIRSTCAP":
      return value.replace(/^./su, (first) => first.toUpperCase());
    case "CAPS":
      return value.replace(
        /(^|[\s\u00A0])(\p{L})/gu,
        (_, sep: string, ch: string) => `${sep}${ch.toUpperCase()}`,
      );
    default:
      return value;
  }
}
