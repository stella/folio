/** The paragraph a table cell ends in, as every reader of a part finds it. */

import {
  getChildElements,
  getLocalName,
  getNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

export const isWordprocessingElement = (
  element: XmlElement,
  localName: string,
): boolean =>
  getLocalName(element.name ?? "") === localName &&
  WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "");

/**
 * The block that decides whether a cell ends in a paragraph, as the parser
 * reads it: the last paragraph or table among the cell's children, content
 * controls and custom XML elements read through.
 */
const lastFlowBlock = (
  children: readonly XmlElement[],
): "paragraph" | "table" | undefined => {
  for (let index = children.length - 1; index >= 0; index -= 1) {
    const child = children[index];
    if (child === undefined) continue;
    if (isWordprocessingElement(child, "p")) return "paragraph";
    if (isWordprocessingElement(child, "tbl")) return "table";
    if (isWordprocessingElement(child, "sdt")) {
      const content = getChildElements(child).find((element) =>
        isWordprocessingElement(element, "sdtContent"),
      );
      const nested = content && lastFlowBlock(getChildElements(content));
      if (nested !== undefined) return nested;
    }
    if (isWordprocessingElement(child, "customXml")) {
      const nested = lastFlowBlock(getChildElements(child));
      if (nested !== undefined) return nested;
    }
  }
  return undefined;
};

/** Whether an element is a cell that is read with a paragraph it lacks. */
export const impliesCellParagraph = (element: XmlElement): boolean =>
  isWordprocessingElement(element, "tc") &&
  lastFlowBlock(getChildElements(element)) !== "paragraph";
