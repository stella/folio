/**
 * What a template's main part is registered as, and what it becomes in a
 * document. Kept apart from the registry, which the editor loads too.
 */
import { OOXML_NS } from "@stll/docx-core/xml/namespaces";

import { replaceContentTypePart } from "./contentTypeRegistry";
import { resolvePackageRelationshipTarget } from "./packageParts";
import {
  getAttribute,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  parseXmlDocument,
} from "./xmlParser";

const WORDPROCESSINGML_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml";

/** Main-part content types of a template, and the document type each becomes. */
export const TEMPLATE_MAIN_TYPES: ReadonlyMap<string, string> = new Map([
  [
    `${WORDPROCESSINGML_CONTENT_TYPE}.template.main+xml`,
    `${WORDPROCESSINGML_CONTENT_TYPE}.document.main+xml`,
  ],
  [
    "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
    "application/vnd.ms-word.document.macroEnabled.main+xml",
  ],
]);

/**
 * Register the main part of a template as a document's. A registry that does
 * not call the part a template stays as it is.
 */
export const documentContentTypes = (xml: string, partName: string): string => {
  const path = resolvePackageRelationshipTarget(partName, "_rels/.rels");
  const root = parseXmlDocument(xml);
  if (
    path === undefined ||
    root === null ||
    getLocalName(root.name) !== "Types" ||
    getNamespaceUri(root) !== OOXML_NS.ct
  ) {
    return xml;
  }
  const extension = path.slice(path.lastIndexOf(".") + 1);
  let byDefault: string | null = null;
  let byOverride: string | null = null;
  for (const element of getChildElements(root)) {
    if (getNamespaceUri(element) !== OOXML_NS.ct) continue;
    const type = getAttribute(element, null, "ContentType");
    const kind = getLocalName(element.name);
    const name = getAttribute(element, null, "PartName");
    if (
      kind === "Override" &&
      name !== null &&
      resolvePackageRelationshipTarget(name, "_rels/.rels")?.toLowerCase() ===
        path.toLowerCase()
    ) {
      byOverride = type;
    } else if (
      kind === "Default" &&
      getAttribute(element, null, "Extension")?.toLowerCase() ===
        extension.toLowerCase()
    ) {
      byDefault = type;
    }
  }
  const contentType = TEMPLATE_MAIN_TYPES.get(byOverride ?? byDefault ?? "");
  return contentType === undefined
    ? xml
    : replaceContentTypePart(xml, { partName, contentType });
};
