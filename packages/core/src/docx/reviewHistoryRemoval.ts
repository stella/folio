import { panic, Result } from "better-result";

import { escapeXmlAttribute } from "@stll/docx-core";
import {
  getXmlSourceRange,
  parseStreamingXmlWithSourceRanges,
} from "@stll/docx-core/xml";
import {
  FOLIO_XML_RESOURCE_LIMITS,
  XmlResourceLimitError,
} from "@stll/docx-core/xml/limits";
import { resolveNamespaceUri } from "@stll/docx-core/xml/namespaces";
import { readDocxZip } from "@stll/docx-core/zip";

import { FOLIO_NAMESPACE_PREFIX } from "./reviewHistoryNamespace";
import { spliceXml, type XmlSplice } from "./selectiveXmlPatch";
import {
  getLocalName,
  getNamespaceUri,
  NAMESPACES,
  resolveAttributeNamespaceUri,
  type XmlElement,
} from "./xmlParser";

const isFolioNamespace = (uri: string | undefined): boolean =>
  uri?.startsWith(FOLIO_NAMESPACE_PREFIX) === true;

/** Read in sequence from {@link TAG_NAME}, so a tag is walked once. */
const ATTRIBUTE = /\s+(?<name>[^\s=<>/"']+)\s*=\s*(?:"[^"]*"|'[^']*')/uy;
const TAG_NAME = /<[^\s<>/"'=]+/uy;

/** The `mc` attributes that list prefixes, or names under them. */
const PREFIX_LISTS: ReadonlySet<string> = new Set([
  "Ignorable",
  "MustUnderstand",
  "PreserveAttributes",
  "PreserveElements",
  "ProcessContent",
]);

type SourceAttribute = { name: string; source: string };

/** What an attribute is written as without folio's markup. */
const withoutFolioMarkup = (
  element: XmlElement,
  { name, source }: SourceAttribute,
): string => {
  const value = String(element.attributes?.[name] ?? "");
  if (name === "xmlns" || name.startsWith("xmlns:"))
    return isFolioNamespace(value) ? "" : source;
  const namespace = resolveAttributeNamespaceUri(element, name);
  if (isFolioNamespace(namespace)) return "";
  if (namespace !== NAMESPACES.mc || !PREFIX_LISTS.has(getLocalName(name)))
    return source;
  const listed = value.split(/\s+/u).filter(Boolean);
  const kept = listed.filter(
    (entry) =>
      !isFolioNamespace(
        resolveNamespaceUri(
          element.namespaceScope,
          entry.split(":", 1)[0] ?? "",
        ),
      ),
  );
  if (kept.length === listed.length) return source;
  return kept.length === 0
    ? ""
    : ` ${name}="${escapeXmlAttribute(kept.join(" "))}"`;
};

type StartTag = { start: number; end: number; newXml: string };

/** The start tag at `start`, up to its last attribute, without folio's markup. */
const rewrittenStartTag = (
  xml: string,
  start: number,
  element: XmlElement,
): StartTag => {
  TAG_NAME.lastIndex = start;
  let newXml =
    TAG_NAME.exec(xml)?.[0] ??
    panic("An element's source range does not open with its tag");
  let end = start + newXml.length;
  for (;;) {
    ATTRIBUTE.lastIndex = end;
    const attribute = ATTRIBUTE.exec(xml);
    if (attribute === null) return { start, end, newXml };
    const [source] = attribute;
    end += source.length;
    newXml += withoutFolioMarkup(element, {
      name: attribute.groups?.["name"] ?? "",
      source,
    });
  }
};

/** A character reference, which a namespace URI may be spelt with. */
const CHARACTER_REFERENCE = /&#(?:x([\dA-Fa-f]+)|(\d+));/gu;

/** Whether `xml` spells folio's namespace prefix anywhere, reading references as XML does. */
const spellsFolioNamespace = (xml: string): boolean =>
  xml.includes(FOLIO_NAMESPACE_PREFIX) ||
  (xml.includes("&#") &&
    xml
      .replace(
        CHARACTER_REFERENCE,
        (reference: string, hex?: string, decimal?: string) => {
          const code =
            hex === undefined ? Number(decimal) : Number.parseInt(hex, 16);
          // The prefix is ASCII; no other character can spell it.
          return code < 0x80 ? String.fromCharCode(code) : reference;
        },
      )
      .includes(FOLIO_NAMESPACE_PREFIX));

/** A part without folio's markup; the part itself when it holds none. */
const partWithoutReviewHistory = (
  path: string,
  xml: string,
): Result<string, XmlResourceLimitError> => {
  if (!spellsFolioNamespace(xml)) return Result.ok(xml);
  const parsed = parseStreamingXmlWithSourceRanges(xml);
  if (parsed.status === "unsupported") {
    const { refusal } = parsed;
    switch (refusal.type) {
      // folio wrote no part that does not read as XML.
      case "markup":
      case "malformedReference":
        return Result.ok(xml);
      // folio's markup may sit in a part too deep to read, so passing it
      // through would leave review history in a package said to have none.
      case "depth": {
        const { maxDepth } = FOLIO_XML_RESOURCE_LIMITS;
        return Result.err(
          new XmlResourceLimitError({
            message: `${path} nests elements deeper than ${String(maxDepth)} levels, so folio cannot remove its review history. Share the package only with its review history, or reduce that part's nesting and remove the history again.`,
            limit: "depth",
            partPath: path,
            observed: maxDepth + 1,
            allowed: maxDepth,
          }),
        );
      }
      default:
        refusal satisfies never;
        return panic("An XML refusal has no handling");
    }
  }
  // A part that is folio's as a whole is no markup beside a tracked change.
  const root = parsed.value.elements?.find(({ type }) => type === "element");
  if (root === undefined || isFolioNamespace(getNamespaceUri(root)))
    return Result.ok(xml);
  const splices: XmlSplice[] = [];
  const pending = [root];
  for (let element = pending.pop(); element; element = pending.pop()) {
    const range = getXmlSourceRange(element);
    if (range !== undefined) {
      if (isFolioNamespace(getNamespaceUri(element))) {
        splices.push({ ...range, newXml: "" });
        continue;
      }
      const tag = rewrittenStartTag(xml, range.start, element);
      if (tag.newXml !== xml.slice(tag.start, tag.end)) splices.push(tag);
    }
    for (const child of element.elements ?? [])
      if (child.type === "element") pending.push(child);
  }
  if (splices.length === 0) return Result.ok(xml);
  return Result.ok(
    spliceXml(xml, splices) ??
      panic("Removing review history broke a comment range"),
  );
};

const XML_PART = /\.(?:xml|rels)$/iu;

/**
 * A package without the markup folio adds beside tracked changes: the
 * attributes and elements in its own namespaces, their declarations, and
 * their prefixes in the `mc` attributes that list them. Everything else stays
 * as it was written, with any header or footer part only that markup named.
 *
 * folio reads that markup to undo a decision exactly as it was made, so keep
 * the package that holds it as the working copy. The result opens as a
 * package another editor wrote: its tracked changes resolve by the general
 * rules alone.
 *
 * Returns the input when it holds no such markup. Rejects with an
 * {@link XmlResourceLimitError} when a part that may hold it nests too deep
 * to read.
 */
export const removeReviewHistory = async (
  buffer: ArrayBuffer,
): Promise<ArrayBuffer> => {
  const zip = await readDocxZip(buffer);
  let changed = false;
  for (const entry of zip.entries()) {
    if (!XML_PART.test(entry.path)) continue;
    // oxlint-disable-next-line no-await-in-loop -- one part is inflated at a time to bound memory
    const xml = await entry.text();
    const rewritten = partWithoutReviewHistory(entry.path, xml);
    if (rewritten.isErr()) throw rewritten.error;
    if (rewritten.value === xml) continue;
    zip.set(entry.path, rewritten.value);
    changed = true;
  }
  return changed ? (await zip.generate()).buffer : buffer;
};
