/**
 * The text of a package part. An XML part may be in UTF-8 or UTF-16
 * (ISO/IEC 29500-2), and every writer here writes UTF-8: a part in UTF-16
 * reads as one that declares UTF-8, so what is spliced into it and written
 * back holds one encoding, the one it names.
 */
import { decodeText } from "@stll/utf8-boundaries";

/** How a part in UTF-16 starts: a byte-order mark, or `<` without one. */
const utf16EncodingOf = (
  bytes: Uint8Array,
): "utf-16le" | "utf-16be" | undefined => {
  // Indexed reads: destructuring would drive the iterator over the buffer.
  const first = bytes.at(0);
  const second = bytes.at(1);
  const third = bytes.at(2);
  const fourth = bytes.at(3);
  // Two zeros next are the rest of a UTF-32 character.
  if (third === 0 && fourth === 0) return undefined;
  if (first === 0xff && second === 0xfe) return "utf-16le";
  if (first === 0xfe && second === 0xff) return "utf-16be";
  if (first === 0x3c && second === 0) return "utf-16le";
  if (first === 0 && second === 0x3c) return "utf-16be";
  return undefined;
};

/** The encoding an XML declaration names, with what precedes it. */
const DECLARED_ENCODING =
  /^(?<before><\?xml\s[^>]*?\bencoding\s*=\s*)(?:"[^"]*"|'[^']*')/u;

/**
 * A part's bytes as text. `byteOrderMark` says what happens to the one a
 * part in UTF-8 may start with: a caller that writes the text back keeps it
 * (the default), a caller that only parses drops it.
 */
export const decodePartText = (
  bytes: Uint8Array,
  { byteOrderMark = "keep" }: { byteOrderMark?: "keep" | "drop" } = {},
): string => {
  const encoding = utf16EncodingOf(bytes);
  return encoding === undefined
    ? decodeText(bytes, { ignoreBOM: byteOrderMark === "keep" })
    : decodeText(bytes, { encoding }).replace(
        DECLARED_ENCODING,
        '$<before>"UTF-8"',
      );
};
