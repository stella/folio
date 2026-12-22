/**
 * Namespace resolution for parsed XML elements, shared by both XML parsers.
 *
 * Kept apart from `xmlParser.ts` so the streaming parser can attach the same
 * context without importing the module that dispatches to it.
 */

import type { XmlElement, XmlNamespaceScope } from "./xmlElement";

export const EMPTY_NAMESPACE_SCOPE: XmlNamespaceScope = { bindings: new Map() };

/**
 * The OOXML namespaces a WordprocessingML package binds, by their customary
 * prefix. The same table as `OOXML_NS` in `@stll/docx-utils`, so code reading
 * either agrees on every URI.
 */
export const OOXML_NS: {
  readonly w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  readonly a: "http://schemas.openxmlformats.org/drawingml/2006/main";
  readonly r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  readonly wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  readonly wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
  readonly wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
  readonly wpc: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
  readonly wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup";
  readonly pic: "http://schemas.openxmlformats.org/drawingml/2006/picture";
  readonly m: "http://schemas.openxmlformats.org/officeDocument/2006/math";
  readonly mc: "http://schemas.openxmlformats.org/markup-compatibility/2006";
  readonly v: "urn:schemas-microsoft-com:vml";
  readonly o: "urn:schemas-microsoft-com:office:office";
  readonly w14: "http://schemas.microsoft.com/office/word/2010/wordml";
  readonly w15: "http://schemas.microsoft.com/office/word/2012/wordml";
  readonly ct: "http://schemas.openxmlformats.org/package/2006/content-types";
  readonly pr: "http://schemas.openxmlformats.org/package/2006/relationships";
} = {
  w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  wp14: "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
  wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  wpc: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
  wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
  mc: "http://schemas.openxmlformats.org/markup-compatibility/2006",
  v: "urn:schemas-microsoft-com:vml",
  o: "urn:schemas-microsoft-com:office:office",
  w14: "http://schemas.microsoft.com/office/word/2010/wordml",
  w15: "http://schemas.microsoft.com/office/word/2012/wordml",
  ct: "http://schemas.openxmlformats.org/package/2006/content-types",
  pr: "http://schemas.openxmlformats.org/package/2006/relationships",
};

/** Bindings supplied by a rebuilt Transitional part to its captured children. */
export const OOXML_NAMESPACE_SCOPE: XmlNamespaceScope = {
  bindings: new Map(Object.entries(OOXML_NS)),
};

export type OoxmlPrefix = keyof typeof OOXML_NS;

/**
 * Reserved by the XML Namespaces recommendation (§3): every document binds
 * this prefix to this URI whether or not it declares `xmlns:xml`, and no
 * document may bind it to anything else. A source that omits the declaration
 * — the overwhelming majority — must still resolve `xml:space`, `xml:lang`
 * and `xml:id` to it, or a reader mistakes the attribute for an unprefixed
 * one and a save drops its prefix.
 */
const XML_RESERVED_PREFIX = "xml";
export const XML_NAMESPACE_URI = "http://www.w3.org/XML/1998/namespace";

/** Reserved by XML Namespaces (§3) for declarations; never an attribute's namespace. */
export const XMLNS_NAMESPACE_URI = "http://www.w3.org/2000/xmlns/";

/**
 * Extension namespaces a rebuilt part binds from its own table, beyond the
 * ones the parser resolves (`OOXML_NS`). With those, every namespace a part
 * writes under a fixed prefix: the serializer's declaration table takes its
 * URIs from here, and foreign namespace assignment keeps clear of the prefixes.
 */
export const EXTENSION_NS: {
  readonly cx: "http://schemas.microsoft.com/office/drawing/2014/chartex";
  readonly cx1: "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex";
  readonly cx2: "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex";
  readonly cx3: "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex";
  readonly cx4: "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex";
  readonly cx5: "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex";
  readonly cx6: "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex";
  readonly cx7: "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex";
  readonly cx8: "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex";
  readonly aink: "http://schemas.microsoft.com/office/drawing/2016/ink";
  readonly am3d: "http://schemas.microsoft.com/office/drawing/2017/model3d";
  readonly oel: "http://schemas.microsoft.com/office/2019/extlst";
  readonly w10: "urn:schemas-microsoft-com:office:word";
  readonly w16: "http://schemas.microsoft.com/office/word/2018/wordml";
  readonly w16cex: "http://schemas.microsoft.com/office/word/2018/wordml/cex";
  readonly w16cid: "http://schemas.microsoft.com/office/word/2016/wordml/cid";
  readonly w16du: "http://schemas.microsoft.com/office/word/2023/wordml/word16du";
  readonly w16sdtdh: "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash";
  readonly w16se: "http://schemas.microsoft.com/office/word/2015/wordml/symex";
  readonly folio: "urn:stella:folio:review-history:1";
  readonly wpi: "http://schemas.microsoft.com/office/word/2010/wordprocessingInk";
  readonly wne: "http://schemas.microsoft.com/office/word/2006/wordml";
} = {
  cx: "http://schemas.microsoft.com/office/drawing/2014/chartex",
  cx1: "http://schemas.microsoft.com/office/drawing/2015/9/8/chartex",
  cx2: "http://schemas.microsoft.com/office/drawing/2015/10/21/chartex",
  cx3: "http://schemas.microsoft.com/office/drawing/2016/5/9/chartex",
  cx4: "http://schemas.microsoft.com/office/drawing/2016/5/10/chartex",
  cx5: "http://schemas.microsoft.com/office/drawing/2016/5/11/chartex",
  cx6: "http://schemas.microsoft.com/office/drawing/2016/5/12/chartex",
  cx7: "http://schemas.microsoft.com/office/drawing/2016/5/13/chartex",
  cx8: "http://schemas.microsoft.com/office/drawing/2016/5/14/chartex",
  aink: "http://schemas.microsoft.com/office/drawing/2016/ink",
  am3d: "http://schemas.microsoft.com/office/drawing/2017/model3d",
  oel: "http://schemas.microsoft.com/office/2019/extlst",
  w10: "urn:schemas-microsoft-com:office:word",
  w16: "http://schemas.microsoft.com/office/word/2018/wordml",
  w16cex: "http://schemas.microsoft.com/office/word/2018/wordml/cex",
  w16cid: "http://schemas.microsoft.com/office/word/2016/wordml/cid",
  w16du: "http://schemas.microsoft.com/office/word/2023/wordml/word16du",
  w16sdtdh: "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash",
  w16se: "http://schemas.microsoft.com/office/word/2015/wordml/symex",
  folio: "urn:stella:folio:review-history:1",
  wpi: "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
  wne: "http://schemas.microsoft.com/office/word/2006/wordml",
};

/** A prefix {@link EXTENSION_NS} binds. */
export type ExtensionPrefix = keyof typeof EXTENSION_NS;

/** Packaging prefixes; they never appear inside a WordprocessingML part. */
export type PackagingPrefix = "ct" | "pr";

const PACKAGING_PREFIXES: ReadonlySet<string> = new Set<PackagingPrefix>([
  "ct",
  "pr",
]);

/**
 * The prefix a rebuilt part writes each canonical namespace under: the
 * parser's and the extension tables, without the packaging namespaces, and
 * `xml`, which no part declares but every part may spell.
 */
export const CANONICAL_NAMESPACE_PREFIX: ReadonlyMap<string, string> = new Map(
  [
    ...Object.entries(OOXML_NS).filter(
      ([prefix]) => !PACKAGING_PREFIXES.has(prefix),
    ),
    ...Object.entries(EXTENSION_NS),
  ]
    .map(([prefix, uri]): [string, string] => [uri, prefix])
    .concat([[XML_NAMESPACE_URI, XML_RESERVED_PREFIX]]),
);

export const resolveNamespaceUri = (
  scope: XmlNamespaceScope | undefined,
  prefix: string,
): string | undefined => {
  let current = scope;
  while (current) {
    const value = current.bindings.get(prefix);
    if (value !== undefined) {
      return value;
    }
    current = current.parent;
  }
  return prefix === XML_RESERVED_PREFIX ? XML_NAMESPACE_URI : undefined;
};

const MARKUP_COMPATIBILITY_URI = OOXML_NS.mc;

/**
 * The URIs an `mc:Ignorable` names, each prefix resolved where the attribute
 * stands; `undefined` when the attribute is not the markup-compatibility one
 * or names nothing bound.
 */
const resolveIgnorableUris = (
  scope: XmlNamespaceScope,
  attribute: string,
  attributes: XmlElement["attributes"],
): ReadonlySet<string> | undefined => {
  const value = attributes?.[attribute];
  if (
    typeof value !== "string" ||
    resolveNamespaceUri(scope, attribute.slice(0, attribute.indexOf(":"))) !==
      MARKUP_COMPATIBILITY_URI
  ) {
    return undefined;
  }
  const uris = new Set<string>();
  for (const prefix of value.split(/\s+/u)) {
    const uri = prefix === "" ? undefined : resolveNamespaceUri(scope, prefix);
    if (uri !== undefined) uris.add(uri);
  }
  return uris.size === 0 ? undefined : uris;
};

/** Attach the element's resolved namespace metadata from its in-scope declarations. */
export const attachXmlNamespaceContext = (
  element: XmlElement,
  inheritedNamespaceScope: XmlNamespaceScope = EMPTY_NAMESPACE_SCOPE,
): XmlNamespaceScope => {
  let localBindings: Map<string, string> | null = null;
  // Every `*:Ignorable` name: which one is the compatibility attribute depends
  // on bindings the element may declare after it.
  let ignorableAttributes: string[] | null = null;
  const attributes = element.attributes;
  if (attributes) {
    // Most elements declare no namespaces. Avoid materializing an entry
    // pair for every ordinary attribute on the way through the tree.
    for (const attribute in attributes) {
      if (!Object.hasOwn(attributes, attribute)) {
        continue;
      }
      if (attribute.endsWith(":Ignorable")) {
        ignorableAttributes ??= [];
        ignorableAttributes.push(attribute);
        continue;
      }
      if (attribute !== "xmlns" && !attribute.startsWith("xmlns:")) {
        continue;
      }
      const value = attributes[attribute];
      if (typeof value !== "string") {
        continue;
      }
      localBindings ??= new Map();
      const prefix =
        attribute === "xmlns" ? "" : attribute.slice("xmlns:".length);
      localBindings.set(prefix, value);
    }
  }
  const declared: XmlNamespaceScope =
    localBindings === null
      ? inheritedNamespaceScope
      : { bindings: localBindings, parent: inheritedNamespaceScope };
  let ignorableUris: ReadonlySet<string> | undefined;
  for (const attribute of ignorableAttributes ?? []) {
    ignorableUris = resolveIgnorableUris(declared, attribute, attributes);
    if (ignorableUris !== undefined) break;
  }
  const namespaceScope =
    ignorableUris === undefined
      ? declared
      : {
          bindings: localBindings ?? new Map(),
          parent: inheritedNamespaceScope,
          ignorableUris,
        };

  Object.defineProperty(element, "namespaceScope", {
    configurable: false,
    enumerable: false,
    value: namespaceScope,
    writable: false,
  });

  const name = element.name ?? "";
  const colonIndex = name.indexOf(":");
  const prefix = colonIndex === -1 ? "" : name.slice(0, colonIndex);
  const namespaceUri = resolveNamespaceUri(namespaceScope, prefix);
  if (namespaceUri !== undefined) {
    Object.defineProperty(element, "namespaceUri", {
      configurable: false,
      enumerable: false,
      value: namespaceUri,
      writable: false,
    });
  }
  return namespaceScope;
};
