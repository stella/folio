import { assertXmlResourceLimits } from "@stll/docx-core/xml/limits";

import type { HeaderFooterType } from "../types/document";
import { parseHeaderFooterType } from "./headerFooterRefParser";
import {
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  OFFICE_RELATIONSHIP_NAMESPACE_URIS,
  parseXml,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

export type HeaderFooterReference = {
  element: "headerReference" | "footerReference";
  /** The parsed `ST_HdrFtr` value, never the raw attribute. */
  type: HeaderFooterType;
  rId: string;
};

/** What a save must not lose from `word/document.xml`. */
export type DocumentSectionFacts = {
  /** `w:sectPr` elements, excluding the prior records inside `w:sectPrChange`. */
  sectionCount: number;
  /** Every header/footer reference, including those inside `w:sectPrChange`. */
  headerFooterReferences: readonly HeaderFooterReference[];
};

const isWordprocessingElement = (
  element: XmlElement,
  localName: string,
): boolean =>
  getLocalName(element.name) === localName &&
  WORDPROCESSINGML_NAMESPACE_URIS.has(getNamespaceUri(element) ?? "");

/** Reverse closing order matches the source reader's right-to-left traversal. */
export const sectionCollector = () => {
  let sectionCount = 0;
  let changes = 0;
  const headerFooterReferences: HeaderFooterReference[] = [];
  const open = (element: XmlElement) => {
    if (isWordprocessingElement(element, "sectPrChange")) changes++;
    if (changes === 0 && isWordprocessingElement(element, "sectPr"))
      sectionCount++;
  };
  const close = (element: XmlElement) => {
    const localName = getLocalName(element.name);
    if (
      localName === "sectPrChange" &&
      isWordprocessingElement(element, localName)
    )
      changes--;
    if (
      (localName === "headerReference" || localName === "footerReference") &&
      isWordprocessingElement(element, localName)
    ) {
      const rId = getAttributeByNamespaceUri(
        element,
        OFFICE_RELATIONSHIP_NAMESPACE_URIS,
        "id",
      );
      if (rId) {
        headerFooterReferences.push({
          element: localName,
          // Read through the parser: a `w:type` outside `ST_HdrFtr` that the
          // parse boundary normalised would otherwise read as a dropped
          // reference when the serialized package states the normalised value.
          type: parseHeaderFooterType(
            getAttributeByNamespaceUri(
              element,
              WORDPROCESSINGML_NAMESPACE_URIS,
              "type",
            ),
          ),
          rId,
        });
      }
    }
  };
  return {
    open,
    close,
    facts: (): DocumentSectionFacts => ({
      sectionCount,
      headerFooterReferences: headerFooterReferences.toReversed(),
    }),
  };
};

/** Read the section facts of a `word/document.xml` string under the shared resource limits. */
export const readDocumentSectionFacts = (xml: string): DocumentSectionFacts => {
  assertXmlResourceLimits({ xml });
  const collector = sectionCollector();
  const visit = (element: XmlElement) => {
    collector.open(element);
    for (const child of getChildElements(element)) visit(child);
    collector.close(element);
  };
  visit(parseXml(xml));
  return collector.facts();
};
