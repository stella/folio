/**
 * The tag's closing `>` and how many attributes it declares.
 *
 * Attributes are counted in the same pass that finds the close: outside a
 * quoted value an `=` in a tag is an attribute assignment and nothing else, so
 * the count is exact for markup the scan accepts, and free.
 */
type TagScan = { close: number; attributes: number };

export const scanXmlTag = (xml: string, start: number): TagScan => {
  let attributes = 0;
  for (let cursor = start; cursor < xml.length; cursor += 1) {
    const code = xml.charCodeAt(cursor);
    if (code === 34 || code === 39) {
      cursor = xml.indexOf(code === 34 ? '"' : "'", cursor + 1);
      if (cursor === -1) return { close: -1, attributes };
      continue;
    }
    if (code === 61) {
      attributes += 1;
      continue;
    }
    if (code === 62) {
      return { close: cursor, attributes };
    }
  }
  return { close: -1, attributes };
};
