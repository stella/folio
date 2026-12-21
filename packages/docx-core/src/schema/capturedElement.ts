import { localName } from "../serialize/numericIdNames";
import { WORD_NAMESPACES } from "../serialize/numericIds";
import { readXml } from "../xml/streamingXmlParser";
import { OOXML_NAMESPACE_SCOPE } from "../xml/xmlNamespaceContext";
import { hasValidNamespaces } from "./sequenceChildren";

export type TableCapture = "tblPr" | "tblGrid" | "trPr" | "tblPrEx" | "tcPr";

/** A writer can replay this entire element, including children it never modelled. */
export const isCapturedElementForm = ({
  xml,
  expected,
}: {
  xml: string;
  expected: TableCapture;
}): boolean => {
  if (
    !/^<[^\s!?/<>]/u.test(xml) ||
    !xml.endsWith(">") ||
    xml.includes("<!") ||
    xml.includes("<?")
  )
    return false;
  const read = readXml(xml, {
    conformance: "well-formed",
    inheritedNamespaceScope: OOXML_NAMESPACE_SCOPE,
  });
  if (read.status === "rejected") return false;
  const root = read.value.elements?.at(0);
  return (
    read.value.elements?.length === 1 &&
    root?.name !== undefined &&
    localName(root.name) === expected &&
    WORD_NAMESPACES.has(root.namespaceUri ?? "") &&
    hasValidNamespaces(root, "tableProperty")
  );
};
