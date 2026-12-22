import { localName } from "../serialize/numericIdNames";
import {
  isValidOoxmlNumericId,
  ooxmlNumericIdDomain,
} from "../serialize/numericIds";
import { readXml, type XmlElement } from "../xml/streamingXmlParser";
import { WORD_NAMESPACES } from "../xml/wordprocessingNamespaces";
import {
  CANONICAL_NAMESPACE_PREFIX,
  OOXML_NAMESPACE_SCOPE,
  OOXML_NS,
  XML_NAMESPACE_URI,
  XMLNS_NAMESPACE_URI,
} from "../xml/xmlNamespaceContext";

const INHERITED_NAMESPACE_BINDINGS: ReadonlyMap<string, string> = new Map([
  ...Object.entries(OOXML_NS),
  ["xml", XML_NAMESPACE_URI],
]);

const namespacePrefix = (qualifiedName: string): string | undefined => {
  const colon = qualifiedName.indexOf(":");
  return colon > 0 ? qualifiedName.slice(0, colon) : undefined;
};

type CaptureKind = "preservedChild" | "tableProperty";

type NamespaceDeclarationOptions = {
  attributes: NonNullable<XmlElement["attributes"]>;
  inherited: ReadonlyMap<string, string>;
  kind: CaptureKind;
};

const applyNamespaceDeclarations = ({
  attributes,
  inherited,
  kind,
}: NamespaceDeclarationOptions): ReadonlyMap<string, string> | undefined => {
  let bindings: Map<string, string> | undefined;
  for (const [name, rawValue] of Object.entries(attributes)) {
    if (name !== "xmlns" && !name.startsWith("xmlns:")) {
      continue;
    }
    if (typeof rawValue !== "string") {
      return undefined;
    }
    const prefix = name === "xmlns" ? "" : name.slice("xmlns:".length);
    const lowerPrefix = prefix.toLowerCase();
    if (
      prefix === "xmlns" ||
      (lowerPrefix.startsWith("xml") && prefix !== "xml") ||
      (prefix === "xml" && rawValue !== XML_NAMESPACE_URI) ||
      (prefix !== "xml" && rawValue === XML_NAMESPACE_URI) ||
      rawValue === XMLNS_NAMESPACE_URI ||
      (prefix !== "" && rawValue === "")
    ) {
      return undefined;
    }
    const protectedBinding = INHERITED_NAMESPACE_BINDINGS.get(prefix);
    if (
      kind === "preservedChild" &&
      protectedBinding !== undefined &&
      protectedBinding !== rawValue
    ) {
      return undefined;
    }
    bindings ??= new Map(inherited);
    bindings.set(prefix, rawValue);
  }
  return bindings ?? inherited;
};

// Property captures can redeclare prefixes and inherit rebuilt part bindings.
const partBindings = new Map(
  Array.from(
    CANONICAL_NAMESPACE_PREFIX,
    ([uri, prefix]) => [prefix, uri] as const,
  ),
);

export const hasValidNamespaces = (
  root: XmlElement,
  kind: CaptureKind,
): boolean => {
  const inherited =
    kind === "preservedChild" ? INHERITED_NAMESPACE_BINDINGS : partBindings;
  const pending: Array<{
    node: XmlElement;
    bindings: ReadonlyMap<string, string>;
  }> = [{ node: root, bindings: inherited }];
  while (pending.length > 0) {
    const current = pending.pop();
    if (current === undefined) {
      continue;
    }
    const { node, bindings: parentBindings } = current;
    const name = node.name;
    if (node.type !== "element" || name === undefined) {
      continue;
    }

    const attributes = node.attributes ?? {};
    const bindings = applyNamespaceDeclarations({
      attributes,
      inherited: parentBindings,
      kind,
    });
    if (bindings === undefined) {
      return false;
    }
    const elementPrefix = namespacePrefix(name);
    if (elementPrefix !== undefined && !bindings.has(elementPrefix)) {
      return false;
    }
    const expandedAttributeNames = new Set<string>();
    for (const attributeName of Object.keys(attributes)) {
      if (attributeName === "xmlns" || attributeName.startsWith("xmlns:")) {
        continue;
      }
      const attributePrefix = namespacePrefix(attributeName);
      if (attributePrefix !== undefined && !bindings.has(attributePrefix)) {
        return false;
      }
      const namespace =
        attributePrefix === undefined ? "" : bindings.get(attributePrefix);
      const expandedName = `${namespace ?? ""}\u0000${localName(attributeName)}`;
      if (expandedAttributeNames.has(expandedName)) {
        return false;
      }
      expandedAttributeNames.add(expandedName);
      if (kind === "tableProperty") {
        const domain = ooxmlNumericIdDomain({
          elementName: name,
          elementNamespace: bindings.get(elementPrefix ?? ""),
          attributeName,
          attributeNamespace:
            attributePrefix === undefined ? undefined : namespace,
        });
        const value = attributes[attributeName];
        if (
          domain !== undefined &&
          (value === undefined || !isValidOoxmlNumericId(value, domain))
        )
          return false;
      }
    }

    for (const child of node.elements ?? []) {
      pending.push({ node: child, bindings });
    }
  }
  return true;
};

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
