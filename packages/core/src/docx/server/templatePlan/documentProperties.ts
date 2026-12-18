/** What the output package says about itself: the source's properties, not the template's. */
import { panic, Result } from "better-result";

import { normalizeAppVersionInExtendedProperties } from "../../appVersionNormalization";
import { getLocalName, getTextContent, type XmlElement } from "../../xmlParser";
import { appendToXmlRoot } from "../../xmlRootInsertion";
import {
  type DocumentPropertiesKind,
  type LoadedPackage,
  readPartText,
} from "./package";
import {
  elementChildren,
  escapeXmlText,
  rangeOf,
  readRawPart,
  spliceXml,
} from "./xml";

const XML_DECLARATION =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

const PROPERTIES_ROOTS = {
  coreProperties: {
    name: "coreProperties",
    namespace:
      "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
  },
  extendedProperties: {
    name: "Properties",
    namespace:
      "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
  },
} as const satisfies Record<
  DocumentPropertiesKind,
  { name: string; namespace: string }
>;

type StatedProperties = { path: string; xml: string; root: XmlElement };

/** The properties part `pkg` names for `kind`, when it reads as one. */
const readProperties = async (
  pkg: LoadedPackage,
  kind: DocumentPropertiesKind,
): Promise<StatedProperties | null> => {
  const path = pkg.propertiesPath(kind);
  const xml = await readPartText(pkg, path);
  // Properties nothing can read do not stop the text.
  if (path === null || Result.isError(xml) || xml.value === null) {
    return null;
  }
  const root = readRawPart(path, xml.value)?.root;
  const { name, namespace } = PROPERTIES_ROOTS[kind];
  return root !== undefined &&
    getLocalName(root.name) === name &&
    root.namespaceUri === namespace
    ? { path, xml: xml.value, root }
    : null;
};

const companiesOf = ({ root }: StatedProperties): XmlElement[] =>
  elementChildren(root).filter(
    ({ name, namespaceUri }) =>
      getLocalName(name) === "Company" && namespaceUri === root.namespaceUri,
  );

const emptyProperties = (kind: DocumentPropertiesKind): string => {
  const { name, namespace } = PROPERTIES_ROOTS[kind];
  return `<${name} xmlns="${namespace}"/>`;
};

/** The root of a part without the elements `dropped`. */
const rootMarkup = (
  { xml, root }: StatedProperties,
  dropped: readonly XmlElement[],
): string => {
  const sourceRange = (element: XmlElement) =>
    rangeOf(element) ?? panic("A parsed element must have a source range.");
  const { start, end } = sourceRange(root);
  return (
    spliceXml(xml, [
      { start: 0, end: start, newXml: "" },
      ...dropped.map((element) => ({ ...sourceRange(element), newXml: "" })),
      { start: end, end: xml.length, newXml: "" },
    ]) ?? panic("Dropping properties must preserve XML ranges.")
  );
};

const extendedProperties = (
  source: StatedProperties | null,
  template: StatedProperties,
): string => {
  const company = companiesOf(template)
    .map((element) => getTextContent(element))
    .find((text) => text.trim() !== "");
  if (company === undefined) {
    return source === null
      ? emptyProperties("extendedProperties")
      : rootMarkup(source, []);
  }
  const { name, namespace } = PROPERTIES_ROOTS.extendedProperties;
  return appendToXmlRoot(
    source === null
      ? emptyProperties("extendedProperties")
      : rootMarkup(source, companiesOf(source)),
    {
      rootName: source?.root.name ?? name,
      markup: `<Company xmlns="${namespace}">${escapeXmlText(company)}</Company>`,
    },
  );
};

type DocumentPropertiesArgs = {
  source: LoadedPackage;
  template: LoadedPackage;
};

/**
 * The properties parts of the output, by path: each one the template states
 * takes the source's content, or none. A title or an author the template
 * states describes the template. Its company stays, and so do its custom
 * properties: a letterhead can show them, and the letterhead is the
 * template's.
 */
export const outputDocumentProperties = async ({
  source,
  template,
}: DocumentPropertiesArgs): Promise<ReadonlyMap<string, string>> => {
  const parts = new Map<string, string>();
  const core = await readProperties(template, "coreProperties");
  if (core !== null) {
    const stated = await readProperties(source, "coreProperties");
    parts.set(
      core.path,
      `${XML_DECLARATION}${stated === null ? emptyProperties("coreProperties") : rootMarkup(stated, [])}`,
    );
  }
  const extended = await readProperties(template, "extendedProperties");
  if (extended !== null) {
    const stated = await readProperties(source, "extendedProperties");
    parts.set(
      extended.path,
      `${XML_DECLARATION}${normalizeAppVersionInExtendedProperties(extendedProperties(stated, extended))}`,
    );
  }
  return parts;
};
