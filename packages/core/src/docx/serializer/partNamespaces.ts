const UnboundNamespacePrefixErrorBase: TaggedErrorClass<"UnboundNamespacePrefixError"> =
  TaggedError("UnboundNamespacePrefixError");
const ForeignNamespacePrefixCollisionErrorBase: TaggedErrorClass<"ForeignNamespacePrefixCollisionError"> =
  TaggedError("ForeignNamespacePrefixCollisionError");

/**
 * Namespace declarations for parts folio rebuilds from the model.
 *
 * A rebuilt part carries content the parser preserved verbatim: raw property
 * XML, text-box bodies, drawing extensions, unmodeled attributes. That content
 * can use any prefix its producer bound on the source part's root, so a
 * hand-maintained declaration list on the serializer silently drops bindings
 * and emits an unbound prefix, which makes the part malformed and the package
 * unopenable. The declarations are therefore derived: every prefix the
 * assembled part actually uses is resolved through {@link OOXML_NAMESPACES},
 * falling back to what the source part bound, and a prefix that resolves to
 * nothing fails the save instead of being written unbound.
 */

import { TaggedError, type TaggedErrorClass } from "better-result";

import {
  assertValidOoxmlNumericIds,
  escapeXmlAttribute,
} from "@stll/docx-core";
import {
  type CanonicalNamespacePrefix,
  foreignAttributesOf,
  type ForeignNamespaceBinding,
  type ForeignNamespacePrefixes,
} from "@stll/docx-core/model";
import {
  EXTENSION_NS,
  OOXML_NS,
  type PackagingPrefix,
} from "@stll/docx-core/xml/namespaces";

import { toTransitionalNamespaceUri } from "../transitionalSpelling";
import { getTextContent, parseXmlDocument } from "../xmlParser";

/**
 * A namespace a rebuilt WordprocessingML part may declare.
 *
 * `ignorable` marks an extension that decorates baseline elements in place
 * (`w14:paraId`, `w16du:dateUtc`, `wp14:sizeRelH`): a consumer that predates it
 * has to be told through `mc:Ignorable` to skip it, or it rejects the part.
 * Extensions reachable only inside an `mc:AlternateContent` choice or an
 * `a:graphicData` payload (`wps`, `wpg`, `wne`, `cx*`) are already gated by
 * that wrapper, so they stay out of the attribute, as mainstream producers
 * leave them.
 */
export type OoxmlNamespace = {
  readonly uri: string;
  readonly ignorable: boolean;
};

/**
 * A prefix folio can bind on a rebuilt part without consulting the source.
 *
 * Every prefix the parser resolves is a member, so a prefix the parser
 * understands can always be written back, and {@link OOXML_NAMESPACES} is total
 * over the union: a member with no entry, or an entry with no member, does not
 * compile. The union is the one foreign namespace assignment keeps clear of,
 * so a foreign URI never takes a prefix this table binds.
 */
export type OoxmlNamespacePrefix = Exclude<
  CanonicalNamespacePrefix,
  PackagingPrefix
>;

/**
 * Every namespace a rebuilt part can declare, in the order producers write them.
 *
 * URIs are taken from docx-core's tables rather than retyped, so the parser,
 * apply-time admission and this table cannot drift.
 */
export const OOXML_NAMESPACES: Readonly<
  Record<OoxmlNamespacePrefix, OoxmlNamespace>
> = {
  wpc: { uri: OOXML_NS.wpc, ignorable: false },
  cx: { uri: EXTENSION_NS.cx, ignorable: false },
  cx1: { uri: EXTENSION_NS.cx1, ignorable: false },
  cx2: { uri: EXTENSION_NS.cx2, ignorable: false },
  cx3: { uri: EXTENSION_NS.cx3, ignorable: false },
  cx4: { uri: EXTENSION_NS.cx4, ignorable: false },
  cx5: { uri: EXTENSION_NS.cx5, ignorable: false },
  cx6: { uri: EXTENSION_NS.cx6, ignorable: false },
  cx7: { uri: EXTENSION_NS.cx7, ignorable: false },
  cx8: { uri: EXTENSION_NS.cx8, ignorable: false },
  mc: { uri: OOXML_NS.mc, ignorable: false },
  aink: { uri: EXTENSION_NS.aink, ignorable: false },
  am3d: { uri: EXTENSION_NS.am3d, ignorable: false },
  o: { uri: OOXML_NS.o, ignorable: false },
  oel: { uri: EXTENSION_NS.oel, ignorable: false },
  r: { uri: OOXML_NS.r, ignorable: false },
  m: { uri: OOXML_NS.m, ignorable: false },
  v: { uri: OOXML_NS.v, ignorable: false },
  wp14: { uri: OOXML_NS.wp14, ignorable: true },
  wp: { uri: OOXML_NS.wp, ignorable: false },
  w10: { uri: EXTENSION_NS.w10, ignorable: false },
  w: { uri: OOXML_NS.w, ignorable: false },
  w14: { uri: OOXML_NS.w14, ignorable: true },
  w15: { uri: OOXML_NS.w15, ignorable: true },
  w16cex: { uri: EXTENSION_NS.w16cex, ignorable: true },
  w16cid: { uri: EXTENSION_NS.w16cid, ignorable: true },
  w16: { uri: EXTENSION_NS.w16, ignorable: true },
  w16du: { uri: EXTENSION_NS.w16du, ignorable: true },
  w16sdtdh: { uri: EXTENSION_NS.w16sdtdh, ignorable: true },
  w16se: { uri: EXTENSION_NS.w16se, ignorable: true },
  folio: { uri: EXTENSION_NS.folio, ignorable: true },
  wpg: { uri: OOXML_NS.wpg, ignorable: false },
  wpi: { uri: EXTENSION_NS.wpi, ignorable: false },
  wne: { uri: EXTENSION_NS.wne, ignorable: false },
  wps: { uri: OOXML_NS.wps, ignorable: false },
  a: { uri: OOXML_NS.a, ignorable: false },
  pic: { uri: OOXML_NS.pic, ignorable: false },
};

/** {@link OOXML_NAMESPACES} keyed for lookup by a prefix read out of markup. */
const NAMESPACE_TABLE: ReadonlyMap<string, OoxmlNamespace> = new Map(
  Object.entries(OOXML_NAMESPACES),
);

/** A rebuilt part uses a prefix that resolves to no namespace URI. */
export class UnboundNamespacePrefixError extends UnboundNamespacePrefixErrorBase<{
  message: string;
  partPath: string;
  prefixes: readonly string[];
}> {}

const XMLNS_ATTRIBUTE_PREFIX = "xmlns:";
/** Bound by the XML specification itself; never declared. */
const RESERVED_PREFIX = "xml";

const isWhitespace = (character: string): boolean =>
  character === " " ||
  character === "\t" ||
  character === "\n" ||
  character === "\r";

const isNameBoundary = (character: string): boolean =>
  isWhitespace(character) ||
  character === ">" ||
  character === "/" ||
  character === "=";

const namePrefix = (qualifiedName: string): string | undefined => {
  const colon = qualifiedName.indexOf(":");
  if (colon <= 0) {
    return undefined;
  }
  const prefix = qualifiedName.slice(0, colon);
  return prefix === RESERVED_PREFIX ? undefined : prefix;
};

const compatibilityPrefixes = (name: string, value: string): string[] => {
  const local = name.slice(name.indexOf(":") + 1);
  const qualified =
    local === "ProcessContent" ||
    local === "PreserveAttributes" ||
    local === "PreserveElements";
  if (!qualified && local !== "Ignorable" && local !== "MustUnderstand")
    return [];
  const decoded = value.includes("&")
    ? getTextContent(parseXmlDocument(`<x>${value}</x>`))
    : value;
  const entries = decoded.split(/[\t\n\r ]+/u).filter(Boolean);
  return qualified
    ? entries.flatMap((entry) => namePrefix(entry) ?? [])
    : entries;
};

type ScannedNames = {
  /** Prefixes carried by element and attribute names. */
  used: ReadonlySet<string>;
  /** `xmlns:*` bindings found in the scanned markup, latest occurrence winning. */
  declared: ReadonlyMap<string, string>;
};

/**
 * Where a scan stops: after the whole markup, after the first start tag, or
 * after the first start tag named `body`, whose declarations alone it keeps.
 */
type ScanStop = "never" | "rootTag" | "bodyTag";

/**
 * Collect prefixes from element and attribute names in one quote-aware pass.
 *
 * Only compatibility lists contribute value prefixes, so a URI or text value
 * containing a colon cannot be mistaken for a namespace prefix. Comments,
 * processing instructions and CDATA are skipped whole, so markup they only
 * mention is never read as a tag.
 */
const scanXmlNames = ({
  xml,
  stop,
  sourceBindings,
}: {
  xml: string;
  stop: ScanStop;
  sourceBindings?: ReadonlyMap<string, string> | undefined;
}): ScannedNames => {
  const used = new Set<string>();
  const declared = new Map<string, string>();
  const length = xml.length;
  let index = 0;

  while (index < length) {
    const tagStart = xml.indexOf("<", index);
    if (tagStart === -1) {
      break;
    }
    index = tagStart + 1;

    if (xml.startsWith("?", index)) {
      const end = xml.indexOf("?>", index);
      if (end === -1) {
        break;
      }
      index = end + 2;
      continue;
    }
    if (xml.startsWith("!--", index)) {
      const end = xml.indexOf("-->", index);
      if (end === -1) {
        break;
      }
      index = end + 3;
      continue;
    }
    if (xml.startsWith("![CDATA[", index)) {
      const end = xml.indexOf("]]>", index);
      if (end === -1) {
        break;
      }
      index = end + 3;
      continue;
    }
    if (xml.startsWith("!", index)) {
      const end = xml.indexOf(">", index);
      if (end === -1) {
        break;
      }
      index = end + 1;
      continue;
    }
    const endTag = xml.startsWith("/", index);
    if (endTag) {
      index += 1;
    }

    const nameStart = index;
    while (index < length && !isNameBoundary(xml[index] ?? ">")) {
      index += 1;
    }
    const elementName = xml.slice(nameStart, index);
    const records =
      stop !== "bodyTag" ||
      (!endTag && elementName.slice(elementName.indexOf(":") + 1) === "body");
    const elementPrefix = namePrefix(elementName);
    if (elementPrefix) {
      used.add(elementPrefix);
    }

    while (index < length) {
      const character = xml[index] ?? ">";
      if (isWhitespace(character) || character === "/") {
        index += 1;
        continue;
      }
      if (character === ">") {
        index += 1;
        break;
      }

      const attributeStart = index;
      while (index < length && !isNameBoundary(xml[index] ?? ">")) {
        index += 1;
      }
      const attributeName = xml.slice(attributeStart, index);

      while (index < length && isWhitespace(xml[index] ?? ">")) {
        index += 1;
      }
      let value = "";
      if (xml[index] === "=") {
        index += 1;
        while (index < length && isWhitespace(xml[index] ?? ">")) {
          index += 1;
        }
        const quote = xml[index];
        if (quote === '"' || quote === "'") {
          const valueEnd = xml.indexOf(quote, index + 1);
          if (valueEnd === -1) {
            index = length;
            break;
          }
          value = xml.slice(index + 1, valueEnd);
          index = valueEnd + 1;
        }
      }

      if (attributeName.startsWith(XMLNS_ATTRIBUTE_PREFIX)) {
        if (records)
          declared.set(
            attributeName.slice(XMLNS_ATTRIBUTE_PREFIX.length),
            value,
          );
        continue;
      }
      const attributePrefix = namePrefix(attributeName);
      if (attributePrefix) {
        used.add(attributePrefix);
        if (
          (NAMESPACE_TABLE.get(attributePrefix)?.uri ??
            declared.get(attributePrefix) ??
            sourceBindings?.get(attributePrefix)) === OOXML_NS.mc
        )
          for (const prefix of compatibilityPrefixes(attributeName, value))
            used.add(prefix);
      }
    }

    if (stop === "rootTag" || (stop === "bodyTag" && records)) {
      break;
    }
  }

  return { used, declared };
};

/**
 * The `xmlns:*` bindings a source part declared on its root element.
 *
 * Reused when the part is rebuilt so a producer-specific prefix that
 * {@link OOXML_NAMESPACES} does not know keeps the URI the document gave it.
 */
export const readRootNamespaceBindings = (
  partXml: string,
): ReadonlyMap<string, string> =>
  scanXmlNames({ xml: partXml, stop: "rootTag" }).declared;

type KeptRootPrefixOptions = {
  /** What the kept root binds, as {@link readRootNamespaceBindings} reads it. */
  rootBindings: ReadonlyMap<string, string>;
  uri: string;
  /** The prefix the serializer spelled `uri` with. */
  preferred: string;
};

/**
 * The prefix a name in `uri` takes on a kept root, and whether the root must
 * declare it: `preferred` or another prefix the root binds to `uri` (Strict
 * and Transitional spellings alike), else `preferred` where the root leaves
 * it free, else its first free numbered form. A prefix the root binds to
 * another namespace is never taken: no declaration on the root can rebind it.
 */
export const keptRootPrefix = ({
  rootBindings,
  uri,
  preferred,
}: KeptRootPrefixOptions): { prefix: string; declare: boolean } => {
  const target = toTransitionalNamespaceUri(uri);
  const bindsTarget = (prefix: string) => {
    const bound = rootBindings.get(prefix);
    return bound !== undefined && toTransitionalNamespaceUri(bound) === target;
  };
  if (bindsTarget(preferred)) return { prefix: preferred, declare: false };
  for (const prefix of rootBindings.keys())
    if (bindsTarget(prefix)) return { prefix, declare: false };
  let prefix = preferred;
  for (let suffix = 2; rootBindings.has(prefix); suffix += 1)
    prefix = `${preferred}${suffix}`;
  return { prefix, declare: true };
};

/**
 * The `xmlns:*` bindings on a part's body start tag, empty when it has none.
 * A replay into the main body binds what the root and the body declare.
 */
export const readBodyNamespaceBindings = (
  partXml: string,
): ReadonlyMap<string, string> =>
  scanXmlNames({ xml: partXml, stop: "bodyTag" }).declared;

/** The prefixes the element and attribute names of `xml` carry. */
export const usedNamespacePrefixes = (xml: string): ReadonlySet<string> =>
  scanXmlNames({ xml, stop: "never" }).used;

/** Two foreign attribute namespaces in one part spell the same prefix. */
export class ForeignNamespacePrefixCollisionError extends ForeignNamespacePrefixCollisionErrorBase<{
  message: string;
  partPath: string;
  prefix: string;
  uris: readonly string[];
}> {}

/**
 * The foreign namespaces the remainders in `model` spell, one URI per prefix.
 *
 * A read and every op leave each URI one prefix across the document, so a
 * prefix spelled for two URIs means a record entered without passing the op
 * owner. The save refuses it: writing either binding would move the other
 * namespace's attributes into it.
 */
const foreignNamespaceBindings = (
  model: unknown,
  partPath: string,
): ForeignNamespacePrefixes => {
  const bindings = new Map<string, ForeignNamespaceBinding>();
  for (const { namespace, foreignNamespace } of foreignAttributesOf(model)) {
    const prefix = foreignNamespace.preferredPrefix;
    const bound = bindings.get(prefix);
    if (bound !== undefined && bound.uri !== namespace)
      throw new ForeignNamespacePrefixCollisionError({
        message: `${partPath} spells the prefix ${prefix} for two namespaces`,
        partPath,
        prefix,
        uris: [bound.uri, namespace],
      });
    if (bound?.compatibility !== "ignorable")
      bindings.set(prefix, {
        uri: namespace,
        compatibility: foreignNamespace.compatibility,
      });
  }
  return bindings;
};

/**
 * What each prefix the serializer writes means: the canonical table's
 * binding, or that of a foreign record in `model`. A kept part that markup
 * written from `model` was spliced into binds its new prefixes from here.
 */
export const writtenPrefixBindings = (
  model: unknown,
  partPath: string,
): ReadonlyMap<string, OoxmlNamespace> => {
  const bindings = new Map(NAMESPACE_TABLE);
  for (const [prefix, { uri, compatibility }] of foreignNamespaceBindings(
    model,
    partPath,
  ))
    bindings.set(prefix, { uri, ignorable: compatibility === "ignorable" });
  return bindings;
};

/** The part a rebuild replaces: where it lives, and what its root element bound. */
export type SourcePart = {
  path: string;
  bindings: ReadonlyMap<string, string>;
};

export type PartElementOptions = {
  /** Package-relative path of the part, reported when a prefix is unbound. */
  partPath: string;
  /** Qualified name of the root element, for example `w:document`. */
  rootName: string;
  /** Root-element attributes other than the namespace declarations. */
  rootAttributes?: string;
  /**
   * Prefixes declared whether or not the body uses them, so the part keeps a
   * stable shape across saves and unmodeled extensions have somewhere to land.
   */
  baselinePrefixes: readonly OoxmlNamespacePrefix[];
  /** Root bindings of the part being replaced, when the save has the source. */
  sourceBindings: ReadonlyMap<string, string> | undefined;
  /**
   * The records the body was written from, walked for the foreign namespaces
   * their attribute remainders spell.
   */
  model: unknown;
  /** Assembled part content, everything between the root tags. */
  body: string;
};

/**
 * Wrap an assembled part body in a root element that declares every prefix the
 * part uses and lists the ignorable ones in `mc:Ignorable`.
 */
export const serializePartElement = ({
  partPath,
  rootName,
  rootAttributes,
  baselinePrefixes,
  sourceBindings,
  model,
  body,
}: PartElementOptions): string => {
  const foreignPrefixes = foreignNamespaceBindings(model, partPath);
  const openingTag = `<${rootName}${rootAttributes ? ` ${rootAttributes}` : ""}`;
  const fromRoot = scanXmlNames({
    xml: `${openingTag}/>`,
    stop: "rootTag",
    sourceBindings,
  });
  const { used, declared } = scanXmlNames({
    xml: body,
    stop: "never",
    sourceBindings,
  });
  const required = new Set<string>([...fromRoot.used, ...used]);

  const bindings = new Map<string, string>();
  for (const prefix of baselinePrefixes) {
    bindings.set(prefix, OOXML_NAMESPACES[prefix].uri);
  }

  const unbound: string[] = [];
  for (const prefix of required) {
    if (bindings.has(prefix)) {
      continue;
    }
    const sourceBinding = sourceBindings?.get(prefix);
    // A rebuilt part is Transitional, so a binding taken from a Strict source
    // has to move with it; keeping the Strict URI would put the prefix's whole
    // subtree back in the vocabulary the rest of the part left behind.
    const uri =
      NAMESPACE_TABLE.get(prefix)?.uri ??
      foreignPrefixes.get(prefix)?.uri ??
      (sourceBinding === undefined
        ? undefined
        : toTransitionalNamespaceUri(sourceBinding));
    if (uri !== undefined) {
      bindings.set(prefix, uri);
      continue;
    }
    // An inner element may bind the prefix for its own subtree; only a prefix
    // nothing binds anywhere would be written unbound.
    if (!declared.has(prefix)) {
      unbound.push(prefix);
    }
  }

  if (unbound.length > 0) {
    const prefixes = unbound.sort();
    throw new UnboundNamespacePrefixError({
      message: `${partPath} uses namespace prefixes bound to no URI: ${prefixes.join(", ")}`,
      partPath,
      prefixes,
    });
  }

  // A foreign namespace read as ignorable stays ignorable: a consumer that
  // predates it must still be told to skip its attributes.
  const isIgnorable = (prefix: string): boolean =>
    NAMESPACE_TABLE.get(prefix)?.ignorable ??
    foreignPrefixes.get(prefix)?.compatibility === "ignorable";
  const hasIgnorable = [...bindings.keys()].some(isIgnorable);
  if (hasIgnorable) {
    // The attribute itself needs the markup-compatibility binding.
    bindings.set("mc", OOXML_NAMESPACES.mc.uri);
  }

  // Baseline order first, then the table's order for what the body added, then
  // source-only prefixes: a part whose body needs nothing extra keeps the exact
  // declaration list it had before, so an unrelated edit does not rewrite it.
  const baseline = new Set<string>(baselinePrefixes);
  const extra = new Set(
    [...bindings.keys()].filter((prefix) => !baseline.has(prefix)),
  );
  const orderedPrefixes = [
    ...baselinePrefixes,
    ...[...NAMESPACE_TABLE.keys()].filter((prefix) => extra.has(prefix)),
    ...[...extra].filter((prefix) => !NAMESPACE_TABLE.has(prefix)).sort(),
  ];
  const attributes = orderedPrefixes.map(
    // SAFETY: every ordered prefix came from `bindings`.
    (prefix) =>
      `xmlns:${prefix}="${escapeXmlAttribute(bindings.get(prefix)!)}"`,
  );
  const ignorable = orderedPrefixes.filter(isIgnorable);
  if (ignorable.length > 0) {
    attributes.push(`mc:Ignorable="${ignorable.join(" ")}"`);
  }

  const xml = `${openingTag} ${attributes.join(" ")}>${body}</${rootName}>`;
  assertValidOoxmlNumericIds(xml, partPath);
  return xml;
};
