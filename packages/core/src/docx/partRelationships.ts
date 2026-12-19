/**
 * The relationship a part needs to another part, found by its type and the
 * part it reaches, and added or removed without rewriting the authored
 * entries around it.
 */
import { panic } from "better-result";

import { escapeXmlAttribute } from "@stll/docx-core";
import { mintRelationshipId } from "@stll/docx-core/model";
import {
  getXmlSourceRange,
  parseStreamingXml,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";

import type { Relationship } from "../types/document";
import { resolvePackageRelationshipTarget } from "./packageParts";
import { PACKAGE_RELATIONSHIPS_NAMESPACE_URI } from "./packageRelationshipsRoot";
import { parseRelationships, relationshipsFromRoot } from "./relsParser";
import { spliceXml } from "./selectiveXmlPatch";
import {
  getAttribute,
  getChildElements,
  getLocalName,
  getNamespacePrefix,
  getNamespaceUri,
  type XmlElement,
} from "./xmlParser";
import { appendToXmlRoot } from "./xmlRootInsertion";

export const EMPTY_RELS_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  `<Relationships xmlns="${PACKAGE_RELATIONSHIPS_NAMESPACE_URI}"></Relationships>`;

type PartRelationship = {
  /** The relationships part, `word/_rels/document.xml.rels` say. */
  relsPath: string;
  type: string;
  /** The part the relationship reaches, as the archive names it. */
  partPath: string;
};

const reaches = (
  { relsPath, partPath }: PartRelationship,
  target: string,
): boolean =>
  resolvePackageRelationshipTarget(target, relsPath) === partPath.toLowerCase();

const isRelationshipsRoot = (element: XmlElement): boolean =>
  getLocalName(element.name) === "Relationships" &&
  getNamespaceUri(element) === PACKAGE_RELATIONSHIPS_NAMESPACE_URI;

/** Preserve the root's namespace binding and all bytes outside the insertion. */
export const relationshipAppender = (
  xml: string,
  reservedIds: Iterable<string> = [],
) => {
  const parsed = parseStreamingXml(xml);
  if (parsed.status !== "parsed") return null;
  const [root, extra] = getChildElements(parsed.value);
  if (!root?.name || extra || !isRelationshipsRoot(root)) return null;
  const rootName = root.name;
  const prefix = getNamespacePrefix(rootName);
  const name = prefix ? `${prefix}:Relationship` : "Relationship";
  const held = new Set(reservedIds);
  for (const child of getChildElements(root)) {
    const id = getAttribute(child, null, "Id");
    if (id !== null) held.add(id);
  }
  // Ids are opaque. Count only suffixes that can be incremented exactly,
  // and still reserve every authored id, including longer numeric ones.
  let next = 1;
  for (const id of held) {
    const number = /^rId(?<number>\d{1,15})$/u.exec(id)?.groups?.["number"];
    if (number !== undefined) next = Math.max(next, Number(number) + 1);
  }
  return {
    root,
    nextId: () => {
      let id = mintRelationshipId(next);
      while (held.has(id)) {
        next += 1;
        id = mintRelationshipId(next);
      }
      next += 1;
      return id;
    },
    /** A snapshot of the original part plus this complete batch. */
    withEntries: (entries: readonly Relationship[]) =>
      entries.length === 0
        ? xml
        : appendToXmlRoot(xml, {
            rootName,
            markup: entries
              .map(
                ({ id, type, target, targetMode }) =>
                  `<${name} Id="${escapeXmlAttribute(id)}" Type="${escapeXmlAttribute(type)}" Target="${escapeXmlAttribute(target)}"${targetMode === "External" ? ' TargetMode="External"' : ""}/>`,
              )
              .join(""),
          }),
  };
};

/**
 * `xml` with the relationship; as it is when it holds it already, and `null`
 * when it is no relationships part.
 */
export const withPartRelationship = (
  xml: string,
  relationship: PartRelationship,
): string | null => {
  const writer = relationshipAppender(xml);
  if (!writer) return null;
  const relationships = relationshipsFromRoot(writer.root);
  for (const { type, target, targetMode } of relationships.values()) {
    if (
      type === relationship.type &&
      targetMode !== "External" &&
      reaches(relationship, target)
    )
      return xml;
  }
  const owner = relationship.relsPath.replace(/_rels\/[^/]*$/u, "");
  const target = relationship.partPath.startsWith(owner)
    ? relationship.partPath.slice(owner.length)
    : `/${relationship.partPath}`;
  return writer.withEntries([
    { id: writer.nextId(), type: relationship.type, target },
  ]);
};

/** `xml` without the relationships of the type that reach the part. */
export const withoutPartRelationship = (
  xml: string,
  relationship: PartRelationship,
): string => {
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  const root =
    parsed.status === "parsed"
      ? getChildElements(parsed.value).find(isRelationshipsRoot)
      : undefined;
  if (root === undefined) return xml;
  const relationships = parseRelationships(xml);
  const splices = getChildElements(root).flatMap((element) => {
    const id = getAttribute(element, null, "Id");
    const target = getAttribute(element, null, "Target");
    if (
      id === null ||
      target === null ||
      relationships.get(id)?.type !== relationship.type ||
      !reaches(relationship, target)
    )
      return [];
    const range =
      getXmlSourceRange(element) ??
      panic("A parsed relationship must have a source range.");
    return [{ ...range, newXml: "" }];
  });
  return (
    spliceXml(xml, splices) ??
    panic("A relationship removal must preserve XML ranges.")
  );
};
