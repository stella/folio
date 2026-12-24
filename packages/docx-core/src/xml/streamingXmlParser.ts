/**
 * folio's one XML reader: a single forward pass that builds the shared
 * element tree, or scans start tags without building one.
 *
 * Every reader in the workspace goes through it, and each states how much it
 * accepts:
 *
 * - `ooxml`: the ordinary contract the DOCX readers parse with. The five
 *   built-in entities and character references to characters XML admits are
 *   decoded; a DOCTYPE, any other reference, mismatched or unclosed markup,
 *   text outside the root and nesting past {@link FOLIO_XML_RESOURCE_LIMITS}
 *   are refused.
 * - `well-formed`: XML 1.0 well-formedness on top of that, for validators. One
 *   root element, valid names, no repeated attribute, no `<` in an attribute
 *   value, comments and processing instructions in their lexical form, and no
 *   characters XML excludes.
 * - `tolerant`: `ooxml`, except that text outside the root is dropped and an
 *   `&` that begins no reference is read as text. A reference XML refuses is
 *   refused, as in `ooxml`.
 *
 * `references: "raw"` keeps each reference as written instead of decoding it,
 * for readers that compare or re-emit source spellings.
 */
import { panic, TaggedError, type TaggedErrorClass } from "better-result";

import { isOoxmlNumericIdAttributeName } from "../serialize/numericIdNames";
import {
  escapeXmlAttribute,
  hasIllegalXmlCharacters,
} from "../serialize/xmlEscape";
import { scanXmlTag } from "./scanXmlTag";
import type { XmlElement, XmlNamespaceScope } from "./xmlElement";
import { isReservedXmlName, isXmlName } from "./xmlNames";
import {
  attachXmlNamespaceContext,
  EMPTY_NAMESPACE_SCOPE,
  OOXML_NS,
  resolveNamespaceUri,
} from "./xmlNamespaceContext";
import {
  assertXmlResourceLimits,
  exceedsUtf8ByteLimit,
  FOLIO_XML_RESOURCE_LIMITS,
  type XmlResourceLimits,
} from "./xmlResourceLimits";

/**
 * How many characters of inherited namespace declarations the captures of one
 * parsed tree may copy in, per character of its source, plus a fixed floor.
 *
 * A capture carries every binding it inherits so it replays on its own. Each
 * copy is one declaration repeated, so without a bound one wide declaration
 * inherited by many captured siblings holds its width once per sibling. A real
 * binding is far shorter than the markup that uses it many times over, so the
 * ratio leaves room for many short captures that each need one, and keeps what
 * a tree's captures hold proportional to the tree's source.
 */
const CAPTURED_NAMESPACE_ALLOWANCE = {
  perSourceCharacter: 32,
  floor: 64 * 1024,
} as const;

export type { XmlElement, XmlNamespaceScope } from "./xmlElement";

type ParseXmlResult =
  | { status: "parsed"; value: XmlElement }
  | { status: "unsupported"; refusal: XmlRefusal };

type ElementFrame = {
  element: XmlElement;
  name: string;
  start?: number;
};

type XmlSourceRange = { readonly start: number; readonly end: number };
const sourceRanges = new WeakMap<XmlElement, XmlSourceRange>();

/** Exact element source ranges, available after a ranged parse or an explicit scan request. */
export const getXmlSourceRange = (
  element: XmlElement,
): XmlSourceRange | undefined => sourceRanges.get(element);

const BUILT_IN_ENTITIES = {
  amp: "&",
  apos: "'",
  gt: ">",
  lt: "<",
  quot: '"',
} as const;

/** How much markup a read accepts; see the module comment. */
export type XmlConformance = "ooxml" | "well-formed" | "tolerant";

/** Whether references are decoded or kept as written. */
export type XmlReferenceHandling = "decode" | "raw";

const XmlReadErrorBase: TaggedErrorClass<"XmlReadError"> =
  TaggedError("XmlReadError");

/** An XML part the reader refused under the conformance its caller asked for. */
export class XmlReadError extends XmlReadErrorBase<{
  message: string;
  reason: string;
}> {}

/** Why a read refused its input. */
export type XmlRefusal =
  | { type: "markup" }
  /** Nesting deeper than `FOLIO_XML_RESOURCE_LIMITS.maxDepth`. */
  | { type: "depth" }
  | {
      /** A reference XML refuses. */
      type: "malformedReference";
      kind: XmlMalformedReferenceKind;
      /** The `&`'s offset in the input, in UTF-16 code units. */
      offset: number;
      /** What stands between `&` and `;`. */
      reference: string;
    };

/**
 * Why XML refuses a reference: it names an entity no declaration defines
 * (`&nbsp;`, `&copy;`, any name but XML's five), or it is a character
 * reference XML refuses: to a character XML 1.0 does not allow (`&#0;`,
 * `&#x1;`, `&#xFFFE;`, a surrogate, past U+10FFFF), with a capital `X`
 * (`&#X41;`), or with digits that are not a number (`&#12ab;`).
 */
export type XmlMalformedReferenceKind =
  "undeclaredEntity" | "invalidCharacterReference";

const MalformedXmlReferenceErrorBase: TaggedErrorClass<"MalformedXmlReferenceError"> =
  TaggedError("MalformedXmlReferenceError");

/**
 * A package part holds a reference XML refuses, so it is not well-formed XML
 * and is not opened.
 */
export class MalformedXmlReferenceError extends MalformedXmlReferenceErrorBase<{
  message: string;
  kind: XmlMalformedReferenceKind;
  /** The package part, e.g. `word/document.xml`. */
  part: string;
  /** The reference's offset in the part's text, in UTF-16 code units. */
  offset: number;
  /** What stands between `&` and `;`. */
  reference: string;
}> {}

type AttributeValueSpan = { start: number; end: number };
type OpenTagVisitor = (
  element: XmlElement,
  attributeValueSpans: ReadonlyMap<string, AttributeValueSpan>,
) => ReadonlyMap<string, string> | null;

type OpenTagScanVisitor = (...args: Parameters<OpenTagVisitor>) => null;

type XmlReplacement = AttributeValueSpan & { value: string };
type Rejected = { status: "unsupported"; reason: string; refusal: XmlRefusal };
type InternalParseXmlResult =
  | { status: "parsed"; value: XmlElement; replacements: XmlReplacement[] }
  | Rejected;

const reject = (reason: string): Rejected => ({
  status: "unsupported",
  reason,
  refusal: { type: "markup" },
});

type ValueRefusalOptions = {
  /** The value as written. */
  raw: string;
  /** Where `raw` starts in the input. */
  start: number;
  reason: string;
};

/** A refused text or attribute value, naming the reference XML refuses when that is why. */
const refuseValue = ({ raw, start, reason }: ValueRefusalOptions): Rejected => {
  const malformed = firstMalformedReference(raw);
  if (malformed === null) return reject(reason);
  const offset = start + malformed.index;
  return {
    status: "unsupported",
    reason: `${describeMalformedReference(malformed)} at offset ${String(offset)}`,
    refusal: {
      type: "malformedReference",
      kind: malformed.kind,
      offset,
      reference: malformed.reference,
    },
  };
};

type AttributeNameOptions = { attributeName: string; elementName: string };

type ElementScanOptions = {
  /** Request a range readable via getXmlSourceRange after a successful scan. */
  trackSourceRange: () => void;
  element: XmlElement;
  attributeValueSpans: ReadonlyMap<string, AttributeValueSpan>;
  nameEnd: number;
  parent: XmlElement | undefined;
};
type ElementScanVisitor = (options: ElementScanOptions) => void;

type StreamingXmlOptions = {
  xml: string;
  visitElement?: ElementScanVisitor;
  /** The attributes whose source spans `visitElement` reads; all by default. */
  retainAttributeSpan?:
    ((options: AttributeNameOptions) => boolean) | undefined;
  inheritedNamespaceScope?: XmlNamespaceScope;
  conformance?: XmlConformance;
  references?: XmlReferenceHandling;
  instructions?: "skip" | "retain";
} & (
  | {
      mode: "tree";
      visitOpenTag?: OpenTagScanVisitor;
      sourceRanges?: "tracked";
    }
  | {
      mode: "attributes";
      visitOpenTag: OpenTagVisitor;
      retainAttribute?: (options: AttributeNameOptions) => boolean;
    }
  | {
      /** A verdict without a tree. */
      mode: "verdict";
      limits?: XmlResourceLimits | undefined;
      visitOpenTag?: undefined;
      /** Report namespace issues without stopping the read. */
      namespaceIssues?: Set<string>;
      observe?: XmlObserver | undefined;
    }
);

/** Reads a text run or attribute value; `null` refuses it. */
type ValueReader = (value: string) => string | null;

type ReadRules = {
  conformance: XmlConformance;
  readValue: ValueReader;
  /** Names already checked against the XML `Name` production in this read. */
  validNames: Set<string> | undefined;
};

type ReadPolicy = {
  conformance: XmlConformance;
  references: XmlReferenceHandling;
};

const valueReaderFor = ({
  conformance,
  references,
}: ReadPolicy): ValueReader => {
  if (conformance === "tolerant") {
    return references === "decode"
      ? (value) =>
          firstMalformedReference(value) === null
            ? decodeTolerantReferences(normalizeLineEndings(value))
            : null
      : (value) =>
          firstMalformedReference(value) === null
            ? normalizeLineEndings(value)
            : null;
  }
  return references === "decode"
    ? (value) => decodeReferences(normalizeLineEndings(value))
    : (value) => {
        const normalized = normalizeLineEndings(value);
        return decodeReferences(normalized) === null ? null : normalized;
      };
};

const readRulesFor = (policy: ReadPolicy): ReadRules => ({
  conformance: policy.conformance,
  readValue: valueReaderFor(policy),
  validNames: policy.conformance === "well-formed" ? new Set() : undefined,
});

// Built on first use: the reference decoders are declared further down.
let defaultRules: ReadRules | undefined;

const unboundPrefixOf = (
  name: string,
  scope: XmlNamespaceScope,
): string | undefined => {
  const colon = name.indexOf(":");
  if (colon <= 0) return undefined;
  const prefix = name.slice(0, colon);
  return resolveNamespaceUri(scope, prefix) ? undefined : prefix;
};

/** A verdict keeps values raw, but namespace names compare after decoding. */
const readDeclarations = (
  { attributes }: XmlElement,
  readValue: (value: string) => string,
): boolean => {
  let declared = false;
  for (const name in attributes) {
    if (name !== "xmlns" && !name.startsWith("xmlns:")) continue;
    declared = true;
    const value = attributes[name];
    if (typeof value === "string" && value.includes("&"))
      attributes[name] = readValue(value);
  }
  return declared;
};

/** Markup-compatibility attributes whose value is a list of prefixes. */
const PREFIX_LIST_ATTRIBUTES: ReadonlySet<string> = new Set([
  "Ignorable",
  "MustUnderstand",
]);

/** The XML `S` production, which separates the entries of a list value. */
const XML_WHITESPACE = /[\t\n\r ]+/u;

type NamespaceIssuesOptions = {
  issues: Set<string>;
  element: XmlElement;
  scope: XmlNamespaceScope;
  /** An attribute value as XML reads it: references decoded. */
  readValue: (value: string) => string;
};

const unbound = (prefix: string) => `an unbound namespace prefix ${prefix}`;

const collectNamespaceIssues = ({
  issues,
  element: { name, namespaceUri, attributes },
  scope,
  readValue,
}: NamespaceIssuesOptions): void => {
  if (!namespaceUri && name !== undefined) {
    const prefix = unboundPrefixOf(name, scope);
    if (prefix !== undefined) issues.add(unbound(prefix));
  }
  if (!attributes) return;
  // Keep the first name inline. Most elements have at most one prefixed
  // attribute. Never concatenate a potentially long URI into every key.
  let firstUri: string | undefined;
  let firstLocal = "";
  let names: Map<string, Set<string>> | undefined;
  for (const attributeName in attributes) {
    if (
      !Object.hasOwn(attributes, attributeName) ||
      attributeName.startsWith("xmlns:")
    )
      continue;
    const colon = attributeName.indexOf(":");
    // Default namespaces never apply to attributes. The tag reader already
    // rejects identical spellings.
    if (colon <= 0) continue;
    const prefix = attributeName.slice(0, colon);
    const uri = resolveNamespaceUri(scope, prefix);
    if (!uri) {
      issues.add(unbound(prefix));
      continue;
    }
    const local = attributeName.slice(colon + 1);
    if (firstUri === undefined) {
      firstUri = uri;
      firstLocal = local;
    } else {
      names ??= new Map([[firstUri, new Set([firstLocal])]]);
      const locals = names.get(uri);
      if (locals === undefined) names.set(uri, new Set([local]));
      else if (locals.has(local))
        issues.add(`the repeated expanded attribute ${attributeName}`);
      else locals.add(local);
    }
    const value = attributes[attributeName];
    if (
      typeof value !== "string" ||
      !PREFIX_LIST_ATTRIBUTES.has(local) ||
      uri !== OOXML_NS.mc
    )
      continue;
    // A consumer resolves each listed prefix where the attribute stands.
    for (const entry of readValue(value).split(XML_WHITESPACE))
      if (entry !== "" && resolveNamespaceUri(scope, entry) === undefined)
        issues.add(unbound(entry));
  }
};

/** What every visitor of a tag that keeps no span is handed, so none may write to it. */
const NO_ATTRIBUTE_VALUE_SPANS: ReadonlyMap<string, AttributeValueSpan> =
  (() => {
    const refuse = (): never => panic("The shared span map is read-only.");
    return Object.freeze(
      Object.assign(new Map<string, AttributeValueSpan>(), {
        set: refuse,
        delete: refuse,
        clear: refuse,
      }),
    );
  })();

const parseStreamingXmlInternal = (
  options: StreamingXmlOptions,
): InternalParseXmlResult => {
  const { xml } = options;
  // Each tree roots in a scope of its own, so the captures of this tree, and
  // of no other, share one allowance sized by this source.
  const allowed =
    CAPTURED_NAMESPACE_ALLOWANCE.perSourceCharacter * xml.length +
    CAPTURED_NAMESPACE_ALLOWANCE.floor;
  const inheritedNamespaceScope: XmlNamespaceScope = {
    bindings: new Map(),
    parent: options.inheritedNamespaceScope ?? EMPTY_NAMESPACE_SCOPE,
    captureAllowance: { remaining: allowed, allowed },
  };
  const rules =
    options.conformance === undefined && options.references === undefined
      ? (defaultRules ??= readRulesFor({
          conformance: "ooxml",
          references: "decode",
        }))
      : readRulesFor({
          conformance: options.conformance ?? "ooxml",
          references: options.references ?? "decode",
        });
  const limits = options.mode === "verdict" ? options.limits : undefined;
  let elements = 0;
  let attributes = 0;
  const wellFormed = rules.conformance === "well-formed";
  const namespaceIssues =
    options.mode === "verdict" ? options.namespaceIssues : undefined;
  const requireBoundPrefixes = namespaceIssues !== undefined;
  // A list value read with its references kept raw is decoded the way this
  // read's conformance decodes it, which already accepted the value.
  const decodeValue = valueReaderFor({
    conformance: rules.conformance,
    references: "decode",
  });
  const observe = options.mode === "verdict" ? options.observe : undefined;
  const readNamespaceValue = (value: string): string =>
    observe !== undefined || (options.references ?? "decode") === "decode"
      ? value
      : (decodeValue(value) ?? panic("An accepted attribute value decodes."));
  const retainInstructions = options.instructions === "retain";
  if (wellFormed && hasIllegalXmlCharacters(xml)) {
    return reject("a character XML does not allow");
  }
  const visitOpenTag = options.visitOpenTag;
  let spanMode: ParseOpenTagOptions["spanMode"] = "none";
  if (visitOpenTag !== undefined)
    spanMode = options.mode === "tree" ? "identities" : "all";
  const visitElement = options.visitElement ?? observe?.visitElement;
  if (visitElement !== undefined) spanMode = "all";
  const openTagOptions = {
    xml,
    start: 0,
    close: 0,
    spanMode,
    // Verdict text stays raw, including whitespace references outside the root.
    rules: observe === undefined ? rules : { ...rules, readValue: decodeValue },
    retainAttribute:
      options.mode === "attributes" ? options.retainAttribute : undefined,
    retainAttributeSpan: options.retainAttributeSpan,
  } satisfies ParseOpenTagOptions;
  const root: XmlElement = { elements: [] };
  const stack: ElementFrame[] = [];
  const replacements: XmlReplacement[] = [];
  const documentStart = xml.charCodeAt(0) === 0xfeff ? 1 : 0;
  let rootElements = 0;
  // A byte-order mark is the encoding's signature, not text before the root.
  let cursor = documentStart;
  let mergeAdjacentText = false;
  const acceptText = (text: string, merge: boolean): boolean => {
    if (wellFormed && text.includes("]]>")) return false;
    if (options.mode === "tree") return appendText(text, stack, merge, rules);
    const decoded = rules.readValue(text);
    return (
      decoded !== null &&
      (stack.length > 0 ||
        isXmlWhitespaceText(decoded) ||
        rules.conformance === "tolerant")
    );
  };

  const refuseText = (raw: string, start: number): Rejected =>
    rules.readValue(raw) === null
      ? refuseValue({ raw, start, reason: "text the reader does not accept" })
      : reject("text the reader does not accept");

  while (cursor < xml.length) {
    const open = xml.indexOf("<", cursor);
    if (open === -1) {
      const text = xml.slice(cursor);
      if (!acceptText(text, mergeAdjacentText)) {
        return refuseText(text, cursor);
      }
      break;
    }

    if (open > cursor) {
      const text = xml.slice(cursor, open);
      if (!acceptText(text, mergeAdjacentText)) {
        return refuseText(text, cursor);
      }
    }
    if (open > cursor) {
      mergeAdjacentText = true;
    }

    if (xml.startsWith("<!--", open)) {
      const close = xml.indexOf("-->", open + 4);
      if (close === -1) {
        return reject("an unclosed comment");
      }
      if (wellFormed) {
        const body = xml.slice(open + 4, close);
        if (body.includes("--") || body.endsWith("-")) {
          return reject("a comment containing --");
        }
      }
      cursor = close + 3;
      continue;
    }

    if (xml.startsWith("<![CDATA[", open)) {
      const close = xml.indexOf("]]>", open + 9);
      if (close === -1) {
        return reject("an unclosed CDATA section");
      }
      // XML 1.0 admits CDATA only inside the root element, whatever it holds.
      if (wellFormed && stack.length === 0) {
        return reject("a CDATA section outside the root element");
      }
      const text = normalizeLineEndings(xml.slice(open + 9, close));
      if (
        !(options.mode === "tree"
          ? appendRawText(text, stack, rules)
          : stack.length > 0 ||
            isXmlWhitespaceText(text) ||
            rules.conformance === "tolerant")
      ) {
        return reject("text outside the root element");
      }
      cursor = close + 3;
      mergeAdjacentText = false;
      continue;
    }

    if (xml.startsWith("<?", open)) {
      const close = xml.indexOf("?>", open + 2);
      if (close === -1) {
        return reject("an unclosed processing instruction");
      }
      const instruction = readInstruction(xml, open, close);
      if (wellFormed) {
        const issue = instructionIssue({
          instruction,
          open,
          documentStart,
          rules,
        });
        if (issue !== null) return reject(issue);
      }
      if (retainInstructions && options.mode === "tree") {
        appendElement(stack.at(-1)?.element ?? root, {
          type: "instruction",
          name: instruction.target,
          instruction: instruction.body,
        });
      }
      cursor = close + 2;
      // Text ends at a processing instruction, though
      // not at a comment; the text on either side stays two nodes, as folio's
      // readers have always seen it.
      mergeAdjacentText = false;
      continue;
    }

    if (xml.startsWith("<!", open)) {
      return reject("a DOCTYPE or markup declaration");
    }

    const { close, attributes: tagAttributes } = scanXmlTag(xml, open + 1);
    if (close === -1) {
      return reject("an unclosed tag");
    }

    if (xml.charCodeAt(open + 1) === 47) {
      if (wellFormed && isXmlWhitespace(xml.charCodeAt(open + 2))) {
        return reject("whitespace before an end-tag name");
      }
      const name = xml.slice(open + 2, close).trim();
      const frame = stack.pop();
      if (!frame || frame.name !== name) {
        return reject("an end tag that does not match its start tag");
      }
      observe?.close(frame.element);
      if (frame.start !== undefined) {
        sourceRanges.set(frame.element, { start: frame.start, end: close + 1 });
      }
      cursor = close + 1;
      mergeAdjacentText = false;
      continue;
    }

    if (limits) {
      elements++;
      attributes += tagAttributes;
      // The lexical preflight owns the first refusal, including simultaneous limits.
      if (
        elements > limits.maxElementsPerPart ||
        elements > limits.maxElementsPerPackage ||
        attributes > limits.maxAttributesPerPart ||
        attributes > limits.maxAttributesPerPackage ||
        stack.length >= limits.maxDepth
      )
        assertXmlResourceLimits({ xml, limits });
    }
    openTagOptions.start = open + 1;
    openTagOptions.close = close;
    const parsedTag = parseOpenTag(openTagOptions);
    if (parsedTag.status === "unsupported") {
      return parsedTag;
    }

    if (stack.length === 0) {
      rootElements += 1;
      if (wellFormed && rootElements > 1) {
        return reject("more than one root element");
      }
    }
    const parent = stack.at(-1)?.element;
    const scope = parent?.namespaceScope ?? inheritedNamespaceScope;
    if (options.mode === "verdict" && !requireBoundPrefixes) {
      // Nothing reads the element; only its nesting is tracked below.
    } else if (
      options.mode === "attributes" &&
      options.retainAttribute !== undefined &&
      parsedTag.element.attributes === undefined
    ) {
      parsedTag.element.namespaceScope = scope;
    } else {
      // A verdict never exposes the tree. Without declarations the parent
      // scope suffices for every prefix check, including compatibility lists.
      const inherited =
        requireBoundPrefixes &&
        observe === undefined &&
        !readDeclarations(parsedTag.element, readNamespaceValue);
      const elementScope = inherited
        ? scope
        : attachXmlNamespaceContext(parsedTag.element, scope);
      if (inherited) parsedTag.element.namespaceScope = scope;
      if (requireBoundPrefixes) {
        collectNamespaceIssues({
          issues: namespaceIssues,
          element: parsedTag.element,
          scope: elementScope,
          readValue: readNamespaceValue,
        });
      }
    }
    let trackRange =
      options.mode === "tree" && options.sourceRanges === "tracked";
    if (namespaceIssues === undefined || namespaceIssues.size === 0)
      visitElement?.({
        trackSourceRange: () => {
          trackRange = true;
        },
        element: parsedTag.element,
        attributeValueSpans:
          parsedTag.attributeValueSpans ?? NO_ATTRIBUTE_VALUE_SPANS,
        nameEnd: parsedTag.nameEnd,
        parent,
      });
    const shouldVisit =
      options.mode === "tree"
        ? parsedTag.attributeValueSpans !== undefined
        : options.mode === "attributes" &&
          (options.retainAttribute === undefined ||
            parsedTag.element.attributes !== undefined);
    const rewritten = shouldVisit
      ? visitOpenTag?.(
          parsedTag.element,
          parsedTag.attributeValueSpans ?? NO_ATTRIBUTE_VALUE_SPANS,
        )
      : null;
    if (rewritten) {
      for (const [attributeName, value] of rewritten) {
        const span = parsedTag.attributeValueSpans?.get(attributeName);
        if (!span) {
          return reject("a rewrite of an attribute the tag does not carry");
        }
        replacements.push({ ...span, value });
      }
    }
    // A self-closing element sits at the same depth an open one would, so
    // the limit applies to both, as the resource preflight counts them.
    if (stack.length >= FOLIO_XML_RESOURCE_LIMITS.maxDepth) {
      return {
        status: "unsupported",
        reason: `nesting deeper than ${String(FOLIO_XML_RESOURCE_LIMITS.maxDepth)} elements`,
        refusal: { type: "depth" },
      };
    }
    if (options.mode === "tree")
      appendElement(parent ?? root, parsedTag.element);
    observe?.open(parsedTag.element);
    if (!parsedTag.selfClosing) {
      stack.push(
        trackRange
          ? { element: parsedTag.element, name: parsedTag.name, start: open }
          : { element: parsedTag.element, name: parsedTag.name },
      );
    } else {
      observe?.close(parsedTag.element);
      if (trackRange)
        sourceRanges.set(parsedTag.element, { start: open, end: close + 1 });
    }
    cursor = close + 1;
    mergeAdjacentText = false;
  }

  if (stack.length > 0) {
    return reject("an unclosed element");
  }
  if (wellFormed && rootElements === 0) {
    return reject("no root element");
  }
  return { status: "parsed", value: root, replacements };
};

/** What a read returned: the tree, or why the reader refused the input. */
export type XmlReadResult =
  | { status: "parsed"; value: XmlElement }
  | { status: "rejected"; reason: string; refusal: XmlRefusal };

export type XmlReadOptions = {
  conformance: XmlConformance;
  /** Defaults to `"decode"`. */
  references?: XmlReferenceHandling;
  /**
   * `"retain"` keeps processing instructions, the XML declaration included,
   * as `{ type: "instruction", name, instruction }` nodes; comments are always
   * dropped.
   */
  instructions?: "skip" | "retain";
  /** The bindings in scope around `xml`, for a fragment captured out of a part. */
  inheritedNamespaceScope?: XmlNamespaceScope;
  /**
   * Called at each start tag, before the element has children. A refused read
   * has visited the tags before the place it stopped.
   */
  visitElement?: ElementScanVisitor | undefined;
  /** The attributes whose source spans `visitElement` reads; all by default. */
  retainAttributeSpan?:
    ((options: AttributeNameOptions) => boolean) | undefined;
};

/** Read `xml` into a tree under the stated conformance, in one pass. */
export const readXml = (
  xml: string,
  {
    conformance,
    references = "decode",
    instructions = "skip",
    inheritedNamespaceScope = EMPTY_NAMESPACE_SCOPE,
    visitElement,
    retainAttributeSpan,
  }: XmlReadOptions,
): XmlReadResult => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "tree",
    conformance,
    references,
    instructions,
    inheritedNamespaceScope,
    ...(visitElement && { visitElement }),
    retainAttributeSpan,
  });
  return parsed.status === "parsed"
    ? { status: "parsed", value: parsed.value }
    : { status: "rejected", reason: parsed.reason, refusal: parsed.refusal };
};

/**
 * The refusal for the first reference in `xml` XML refuses, outside comments,
 * CDATA sections and processing instructions, or `null`. A part with none, or
 * one refused first for its markup, answers `null`.
 */
export const malformedXmlReferenceError = (
  part: string,
  xml: string,
): MalformedXmlReferenceError | null => {
  // Most parts hold no such reference; only those that might are read.
  if (firstMalformedReference(xml) === null) return null;
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "verdict",
    conformance: "tolerant",
    references: "raw",
  });
  if (
    parsed.status === "parsed" ||
    parsed.refusal.type !== "malformedReference"
  )
    return null;
  const { kind, offset, reference } = parsed.refusal;
  return new MalformedXmlReferenceError({
    message: `${part} refers to ${describeMalformedReference({ kind, reference })} at offset ${String(offset)}; it is not well-formed XML.`,
    kind,
    part,
    offset,
    reference,
  });
};

type XmlObserver = {
  /** Visit source spans only while every name is bound and the scan has no issues. */
  visitElement?: ElementScanVisitor;
  open: (element: XmlElement) => void;
  close: (element: XmlElement) => void;
};

type WellFormedXmlOptions = {
  /** Enforce the resource preflight for a single part, before reporting XML issues. */
  limits?: XmlResourceLimits;
  namespaces: "require-bound-prefixes";
  /** Observe resolved tags with decoded attributes. Discard partial facts on refusal. */
  observe?: XmlObserver;
};

/**
 * Every reason `xml` is not well-formed XML, in document order, empty when it
 * is. `require-bound-prefixes` also checks the in-scope bindings of element
 * and attribute names, and of each prefix an `mc:Ignorable` or
 * `mc:MustUnderstand` lists, and requires unique expanded attribute names.
 * Namespace issues are listed once and the read continues past them.
 *
 * Stricter than XML 1.0 in one respect: an element or attribute named like a
 * built-in object property (`__proto__`, `constructor`, `toString`, ...) is
 * refused even though XML allows the name, because every folio reader keys
 * plain objects by name and refuses it too; a part this accepts is one they
 * can read.
 */
export const wellFormedXmlIssues = (
  xml: string,
  options?: WellFormedXmlOptions,
): string[] => {
  const issues = new Set<string>();
  const limits = options?.limits;
  if (limits && exceedsUtf8ByteLimit(xml, limits.maxBytes))
    assertXmlResourceLimits({ xml, limits });
  const parsed = parseStreamingXmlInternal({
    limits,
    xml,
    mode: "verdict",
    conformance: "well-formed",
    references: "raw",
    ...(options === undefined
      ? {}
      : { namespaceIssues: issues, observe: options.observe }),
  });
  if (parsed.status !== "parsed") {
    // A stopped parse has not checked the remainder of a carried part.
    if (limits) assertXmlResourceLimits({ xml, limits });
    issues.add(parsed.reason);
  }
  return [...issues];
};

/** The first of {@link wellFormedXmlIssues}, or `null` when there is none. */
export const wellFormedXmlIssue = (
  xml: string,
  options?: WellFormedXmlOptions,
): string | null => wellFormedXmlIssues(xml, options).at(0) ?? null;

/** What a tree read answers: the tree, or why the input was refused. */
const treeResult = (parsed: InternalParseXmlResult): ParseXmlResult =>
  parsed.status === "parsed"
    ? { status: "parsed", value: parsed.value }
    : { status: "unsupported", refusal: parsed.refusal };

/**
 * @param inheritedNamespaceScope the bindings in scope around `xml`, for a
 *   fragment captured out of a part whose root declared them.
 */
export const parseStreamingXml = (
  xml: string,
  inheritedNamespaceScope: XmlNamespaceScope = EMPTY_NAMESPACE_SCOPE,
): ParseXmlResult => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "tree",
    inheritedNamespaceScope,
  });
  return treeResult(parsed);
};

/** Retain source spans for every element without changing the parsed namespace tree. */
export const parseStreamingXmlWithSourceRanges = (
  xml: string,
  inheritedNamespaceScope: XmlNamespaceScope = EMPTY_NAMESPACE_SCOPE,
): ParseXmlResult => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "tree",
    inheritedNamespaceScope,
    sourceRanges: "tracked",
  });
  return treeResult(parsed);
};

/** Retain the body tree while collecting identities for import repair. */
export const parseStreamingXmlWithIdentityVisitor = (
  xml: string,
  visitOpenTag: OpenTagScanVisitor,
): ParseXmlResult => {
  const parsed = parseStreamingXmlInternal({ xml, mode: "tree", visitOpenTag });
  return treeResult(parsed);
};

type XmlRewriteResult =
  { status: "rewritten"; value: string } | { status: "unsupported" };

type RewriteAttributesOptions = {
  xml: string;
  visitOpenTag: OpenTagVisitor;
  /** The written form of a value; undefined refuses the rewrite. */
  spell: (value: string) => string | undefined;
};

const rewriteAttributes = ({
  xml,
  visitOpenTag,
  spell,
}: RewriteAttributesOptions): XmlRewriteResult => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "attributes",
    visitOpenTag,
  });
  if (parsed.status === "unsupported") {
    return { status: "unsupported" };
  }
  const chunks: string[] = [];
  let cursor = 0;
  for (const replacement of parsed.replacements.toSorted(
    (left, right) => left.start - right.start,
  )) {
    const spelled = spell(replacement.value);
    if (spelled === undefined) return { status: "unsupported" };
    chunks.push(xml.slice(cursor, replacement.start), spelled);
    cursor = replacement.end;
  }
  chunks.push(xml.slice(cursor));
  return { status: "rewritten", value: chunks.join("") };
};

/** Rewrite selected decimal attribute values while preserving every other source byte. */
export const rewriteStreamingXmlDecimalAttributes = (
  xml: string,
  visitOpenTag: OpenTagVisitor,
): XmlRewriteResult =>
  rewriteAttributes({
    xml,
    visitOpenTag,
    spell: (value) => (/^\d+$/u.test(value) ? value : undefined),
  });

/** Rewrite selected attribute values, escaped, while preserving every other source byte. */
export const rewriteStreamingXmlAttributes = (
  xml: string,
  visitOpenTag: OpenTagVisitor,
): XmlRewriteResult =>
  rewriteAttributes({ xml, visitOpenTag, spell: escapeXmlAttribute });

/** Visit identity attributes and namespace bindings without building an XML tree. */
export const scanStreamingXmlNumericIdAttributes = (
  xml: string,
  visitOpenTag: OpenTagScanVisitor,
):
  | {
      status: "unsupported";
    }
  | {
      status: "scanned";
    } => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "attributes",
    visitOpenTag,
    retainAttribute: ({ attributeName, elementName }) => {
      if (attributeName === "xmlns" || attributeName.startsWith("xmlns:"))
        return true;
      return isOoxmlNumericIdAttributeName({ elementName, attributeName });
    },
  });
  return parsed.status === "parsed"
    ? { status: "scanned" as const }
    : { status: "unsupported" };
};

/** Visit namespace-resolved start tags and source spans without building a tree. */
export const scanStreamingXmlElements = (
  xml: string,
  visitElement: ElementScanVisitor,
  inheritedNamespaceScope: XmlNamespaceScope = EMPTY_NAMESPACE_SCOPE,
  /** The attributes whose source spans `visitElement` reads; all by default. */
  retainAttributeSpan?: (options: AttributeNameOptions) => boolean,
):
  | {
      status: "unsupported";
      refusal: XmlRefusal;
    }
  | {
      status: "scanned";
    } => {
  const parsed = parseStreamingXmlInternal({
    xml,
    mode: "attributes",
    visitOpenTag: () => null,
    visitElement,
    inheritedNamespaceScope,
    retainAttributeSpan,
  });
  return parsed.status === "parsed"
    ? { status: "scanned" as const }
    : { status: "unsupported", refusal: parsed.refusal };
};

const DRAWING_MAIN_BY_WORDPROCESSING_DRAWING = new Map([
  [OOXML_NS.wp, OOXML_NS.a],
  [
    "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
    "http://purl.oclc.org/ooxml/drawingml/main",
  ],
]);

/** Restore the namespace of an unbound graphic inside a WordprocessingDrawing anchor or inline. */
export const repairMissingDrawingNamespace = (xml: string): string => {
  const chunks: string[] = [];
  let cursor = 0;
  const scanned = scanStreamingXmlElements(
    xml,
    ({ element, parent, nameEnd }) => {
      if (
        element.name === undefined ||
        element.namespaceUri !== undefined ||
        parent?.name === undefined ||
        parent.namespaceUri === undefined
      )
        return;

      const separator = element.name.indexOf(":");
      if (separator < 1 || element.name.slice(separator + 1) !== "graphic")
        return;
      const prefix = element.name.slice(0, separator);
      if (prefix === "xmlns" || !isXmlName(prefix)) return;
      const localName = parent.name.slice(parent.name.indexOf(":") + 1);
      if (localName !== "anchor" && localName !== "inline") return;
      const namespace = DRAWING_MAIN_BY_WORDPROCESSING_DRAWING.get(
        parent.namespaceUri,
      );
      if (namespace === undefined) return;
      chunks.push(
        xml.slice(cursor, nameEnd),
        ` xmlns:${prefix}="${namespace}"`,
      );
      cursor = nameEnd;
    },
  );
  if (scanned.status !== "scanned" || chunks.length === 0) return xml;
  chunks.push(xml.slice(cursor));
  return chunks.join("");
};

type ParsedOpenTag =
  | {
      status: "parsed";
      element: XmlElement;
      name: string;
      nameEnd: number;
      selfClosing: boolean;
      attributeValueSpans: ReadonlyMap<string, AttributeValueSpan> | undefined;
    }
  | Rejected;

type ParseOpenTagOptions = {
  xml: string;
  start: number;
  close: number;
  spanMode: "none" | "all" | "identities";
  rules: ReadRules;
  retainAttribute?: ((options: AttributeNameOptions) => boolean) | undefined;
  retainAttributeSpan?:
    ((options: AttributeNameOptions) => boolean) | undefined;
};

const parseOpenTag = ({
  xml,
  start,
  close,
  spanMode,
  rules,
  retainAttribute,
  retainAttributeSpan,
}: ParseOpenTagOptions): ParsedOpenTag => {
  const { validNames } = rules;
  if (validNames !== undefined && isXmlWhitespace(xml.charCodeAt(start))) {
    return reject("whitespace before a start-tag name");
  }
  let cursor = skipWhitespace(xml, start, close);
  const nameStart = cursor;
  cursor = scanName(xml, cursor, close);
  if (cursor === nameStart) {
    return reject("a start tag without a name");
  }

  const name = xml.slice(nameStart, cursor);
  const nameEnd = cursor;
  if (isReservedXmlName(name)) {
    return reject(`the reserved name ${name}`);
  }
  if (validNames !== undefined && !isValidName(name, validNames)) {
    return reject(`the invalid element name ${name}`);
  }
  let attributes: Record<string, string> | undefined;
  let attributeValueSpans: Map<string, AttributeValueSpan> | undefined;
  let selfClosing = false;

  while (cursor < close) {
    const separated = cursor;
    cursor = skipWhitespace(xml, cursor, close);
    if (cursor >= close) {
      break;
    }
    if (xml.charCodeAt(cursor) === 47) {
      selfClosing = true;
      if (validNames !== undefined && cursor + 1 !== close) {
        return reject("characters between / and > in an empty-element tag");
      }
      cursor = skipWhitespace(xml, cursor + 1, close);
      if (cursor !== close) {
        return reject("characters after / in a start tag");
      }
      break;
    }
    if (validNames !== undefined && cursor === separated) {
      return reject("attributes without whitespace between them");
    }

    const attributeNameStart = cursor;
    cursor = scanName(xml, cursor, close);
    if (cursor === attributeNameStart) {
      return reject("an attribute without a name");
    }
    const attributeName = xml.slice(attributeNameStart, cursor);
    if (isReservedXmlName(attributeName)) {
      return reject(`the reserved name ${attributeName}`);
    }
    if (validNames !== undefined && !isValidName(attributeName, validNames)) {
      return reject(`the invalid attribute name ${attributeName}`);
    }
    cursor = skipWhitespace(xml, cursor, close);
    if (xml.charCodeAt(cursor) !== 61) {
      return reject(`the attribute ${attributeName} without a value`);
    }
    cursor = skipWhitespace(xml, cursor + 1, close);

    const quote = xml.charCodeAt(cursor);
    if (quote !== 34 && quote !== 39) {
      return reject(`the unquoted attribute ${attributeName}`);
    }
    const valueStart = cursor + 1;
    cursor = xml.indexOf(quote === 34 ? '"' : "'", valueStart);
    if (cursor === -1 || cursor > close) {
      return reject(`the unterminated attribute ${attributeName}`);
    }
    const raw = xml.slice(valueStart, cursor);
    if (validNames !== undefined && raw.includes("<")) {
      return reject(`a < in the attribute ${attributeName}`);
    }
    const decoded = rules.readValue(raw);
    if (decoded === null) {
      return refuseValue({
        raw,
        start: valueStart,
        reason: `a reference the reader does not accept in ${attributeName}`,
      });
    }
    if (
      retainAttribute === undefined ||
      retainAttribute({ attributeName, elementName: name })
    ) {
      attributes ??= {};
      if (
        validNames !== undefined &&
        Object.hasOwn(attributes, attributeName)
      ) {
        return reject(`the repeated attribute ${attributeName}`);
      }
      attributes[attributeName] = decoded;
      if (
        (spanMode === "all" &&
          (retainAttributeSpan === undefined ||
            retainAttributeSpan({ elementName: name, attributeName }))) ||
        (spanMode === "identities" &&
          isOoxmlNumericIdAttributeName({ elementName: name, attributeName }))
      ) {
        attributeValueSpans ??= new Map();
        attributeValueSpans.set(attributeName, {
          start: valueStart,
          end: cursor,
        });
      }
    }
    cursor += 1;
  }

  const element: XmlElement = { type: "element", name };
  if (attributes) {
    element.attributes = attributes;
  }
  return {
    status: "parsed",
    element,
    name,
    nameEnd,
    selfClosing,
    attributeValueSpans,
  };
};

const appendElement = (parent: XmlElement, child: XmlElement): void => {
  parent.elements ??= [];
  parent.elements.push(child);
};

const appendText = (
  text: string,
  stack: ElementFrame[],
  mergeAdjacentText: boolean,
  rules: ReadRules,
): boolean => {
  if (text.length === 0) {
    return true;
  }
  const decoded = rules.readValue(text);
  if (decoded === null) {
    return false;
  }
  const parent = stack.at(-1)?.element;
  const previous = mergeAdjacentText ? parent?.elements?.at(-1) : undefined;
  if (previous?.type === "text" && typeof previous.text === "string") {
    previous.text += decoded;
    return true;
  }
  return appendRawText(decoded, stack, rules);
};

const appendRawText = (
  text: string,
  stack: ElementFrame[],
  rules: ReadRules,
): boolean => {
  const parent = stack.at(-1)?.element;
  if (!parent) {
    return isXmlWhitespaceText(text) || rules.conformance === "tolerant";
  }
  appendElement(parent, { type: "text", text });
  return true;
};

type ProcessingInstruction = { target: string; body: string };

const readInstruction = (
  xml: string,
  open: number,
  close: number,
): ProcessingInstruction => {
  let targetEnd = open + 2;
  while (targetEnd < close && !isXmlWhitespace(xml.charCodeAt(targetEnd))) {
    targetEnd += 1;
  }
  return {
    target: xml.slice(open + 2, targetEnd),
    body: xml.slice(targetEnd, close).trim(),
  };
};

type InstructionIssueOptions = {
  instruction: ProcessingInstruction;
  open: number;
  documentStart: number;
  rules: ReadRules;
};

/** XML 1.0 §2.8: a declaration opens with `version="1.<digits>"`. */
const XML_DECLARATION_VERSION = /^version\s*=\s*(["'])1\.\d+\1(?:\s|$)/u;

const instructionIssue = ({
  instruction: { target, body },
  open,
  documentStart,
  rules,
}: InstructionIssueOptions): string | null => {
  if (!isValidName(target, rules.validNames ?? new Set())) {
    return "a processing instruction without a valid target";
  }
  if (target.toLowerCase() !== "xml") {
    return null;
  }
  if (target !== "xml" || open !== documentStart) {
    return "an XML declaration after the start of the document";
  }
  return XML_DECLARATION_VERSION.test(body)
    ? null
    : "an XML declaration without a version";
};

const isXmlWhitespace = (code: number): boolean =>
  code === 9 || code === 10 || code === 13 || code === 32;

/**
 * Whether `text` is only the whitespace XML 1.0 admits outside the root:
 * space, tab, CR and LF. `String.prototype.trim` also strips U+00A0 and
 * other Unicode spaces, which XML does not.
 */
const isXmlWhitespaceText = (text: string): boolean => {
  for (let index = 0; index < text.length; index += 1) {
    if (!isXmlWhitespace(text.charCodeAt(index))) return false;
  }
  return true;
};

const skipWhitespace = (xml: string, start: number, limit: number): number => {
  let cursor = start;
  while (cursor < limit && isXmlWhitespace(xml.charCodeAt(cursor))) {
    cursor += 1;
  }
  return cursor;
};

const scanName = (xml: string, start: number, limit: number): number => {
  let cursor = start;
  while (cursor < limit) {
    const code = xml.charCodeAt(cursor);
    if (isXmlWhitespace(code) || code === 47 || code === 61 || code === 62) {
      break;
    }
    cursor += 1;
  }
  return cursor;
};

const isValidName = (name: string, validNames: Set<string>): boolean => {
  if (validNames.has(name)) return true;
  if (!isXmlName(name)) return false;
  validNames.add(name);
  return true;
};

/** XML 1.0 §2.2 `Char`. */
const isXmlCharacter = (codePoint: number): boolean =>
  codePoint === 0x09 ||
  codePoint === 0x0a ||
  codePoint === 0x0d ||
  (codePoint >= 0x20 && codePoint <= 0xd7ff) ||
  (codePoint >= 0xe000 && codePoint <= 0xfffd) ||
  (codePoint >= 0x10000 && codePoint <= 0x10ffff);

/**
 * Decode every reference in `value`; `null` when one is refused.
 *
 * {@link decodeReference} answers for the text between `&` and `;`, and a
 * `null` there refuses the whole value.
 */
const decodeReferences = (value: string): string | null => {
  const firstEntity = value.indexOf("&");
  if (firstEntity === -1) {
    return value;
  }

  const parts: string[] = [];
  let cursor = 0;
  let entityStart = firstEntity;
  while (entityStart !== -1) {
    parts.push(value.slice(cursor, entityStart));
    const entityEnd = value.indexOf(";", entityStart + 1);
    if (entityEnd === -1) {
      return null;
    }
    const decoded = decodeReference(value.slice(entityStart + 1, entityEnd));
    if (decoded === null) {
      return null;
    }
    parts.push(decoded);
    cursor = entityEnd + 1;
    entityStart = value.indexOf("&", cursor);
  }
  parts.push(value.slice(cursor));
  return parts.join("");
};

const normalizeLineEndings = (value: string): string => {
  if (!value.includes("\r")) {
    return value;
  }
  return value.replaceAll("\r\n", "\n").replaceAll("\r", "\n");
};

const builtInEntity = (entity: string): string | null => {
  switch (entity) {
    case "amp":
      return BUILT_IN_ENTITIES.amp;
    case "apos":
      return BUILT_IN_ENTITIES.apos;
    case "gt":
      return BUILT_IN_ENTITIES.gt;
    case "lt":
      return BUILT_IN_ENTITIES.lt;
    case "quot":
      return BUILT_IN_ENTITIES.quot;
    default:
      return null;
  }
};

/**
 * The character an `&#...;` body refers to, or `null`. XML 1.0 §4.1: decimal
 * digits after `#`, or hexadecimal digits after a lower-case `#x` (`&#X41;`
 * refers to nothing), to a character §2.2 admits.
 */
const parseCharacterReference = (entity: string): number | null => {
  if (entity.charCodeAt(0) !== 35) {
    return null;
  }
  const hexadecimal = entity.charAt(1) === "x";
  const digits = entity.slice(hexadecimal ? 2 : 1);
  if (digits.length === 0 || !hasOnlyDigits(digits, hexadecimal)) {
    return null;
  }
  const codePoint = Number.parseInt(digits, hexadecimal ? 16 : 10);
  return Number.isInteger(codePoint) && isXmlCharacter(codePoint)
    ? codePoint
    : null;
};

/** The built-in entities and references to characters XML allows. */
const decodeReference = (entity: string): string | null => {
  const builtIn = builtInEntity(entity);
  if (builtIn !== null) return builtIn;
  const codePoint = parseCharacterReference(entity);
  return codePoint === null ? null : String.fromCodePoint(codePoint);
};

type MalformedReference = {
  index: number;
  kind: XmlMalformedReferenceKind;
  reference: string;
};

const describeMalformedReference = ({
  kind,
  reference,
}: Pick<MalformedReference, "kind" | "reference">): string => {
  switch (kind) {
    case "undeclaredEntity":
      return `the undeclared entity &${reference};`;
    case "invalidCharacterReference":
      return `the character reference &${reference};, which XML does not allow,`;
    default: {
      const unreachable: never = kind;
      return unreachable;
    }
  }
};

/** What a numeric reference spells: `#`, digits or letters, nothing else. */
const NUMERIC_REFERENCE_SHAPE = /^#[0-9A-Za-z]+$/u;

/**
 * The first reference in `value` XML refuses, or `null`: an `&Name;` naming
 * none of XML's five built-in entities, or an `&#...;` that is no reference to
 * a character XML 1.0 allows. An `&` that does not begin a syntactic
 * reference is neither.
 */
const firstMalformedReference = (value: string): MalformedReference | null => {
  let cursor = value.indexOf("&");
  while (cursor !== -1) {
    const end = value.indexOf(";", cursor + 1);
    if (end === -1) return null;
    const reference = value.slice(cursor + 1, end);
    if (reference.charCodeAt(0) === 35) {
      if (
        NUMERIC_REFERENCE_SHAPE.test(reference) &&
        parseCharacterReference(reference) === null
      )
        return { index: cursor, kind: "invalidCharacterReference", reference };
    } else if (builtInEntity(reference) === null && isXmlName(reference))
      return { index: cursor, kind: "undeclaredEntity", reference };
    cursor = value.indexOf("&", cursor + 1);
  }
  return null;
};

/** The longest reference body earlier releases looked for a `;` within. */
const LEGACY_REFERENCE_WINDOW = 32;

/**
 * Whether an `ooxml` read and a `tolerant` one may spell a value of `xml`
 * apart though both accept it: a character reference too long for the
 * tolerant window is decoded by the first and left as written by the second.
 */
export const mayReadDifferentlyTolerant = (xml: string): boolean => {
  let cursor = xml.indexOf("&#");
  while (cursor !== -1) {
    const end = xml.indexOf(";", cursor);
    if (end === -1) return false;
    if (end - cursor > LEGACY_REFERENCE_WINDOW) return true;
    cursor = xml.indexOf("&#", end);
  }
  return false;
};

const decodeTolerantReferences = (value: string): string => {
  const parts: string[] = [];
  let literalStart = 0;
  let cursor = value.indexOf("&");
  while (cursor !== -1) {
    let end = cursor + 1;
    while (
      end < value.length &&
      value.charCodeAt(end) !== 59 &&
      end - cursor <= LEGACY_REFERENCE_WINDOW
    ) {
      end += 1;
    }
    if (end >= value.length || value.charCodeAt(end) !== 59) {
      cursor = value.indexOf("&", cursor + 1);
      continue;
    }
    const entity = value.slice(cursor + 1, end);
    const decoded = entity.length === 0 ? null : decodeReference(entity);
    if (decoded === null) {
      cursor = value.indexOf("&", cursor + 1);
      continue;
    }
    parts.push(value.slice(literalStart, cursor), decoded);
    literalStart = end + 1;
    cursor = value.indexOf("&", literalStart);
  }
  if (parts.length === 0) {
    return value;
  }
  parts.push(value.slice(literalStart));
  return parts.join("");
};

const hasOnlyDigits = (value: string, hexadecimal: boolean): boolean => {
  for (let index = 0; index < value.length; index += 1) {
    const code = value.charCodeAt(index);
    const decimal = code >= 48 && code <= 57;
    const lowerHex = hexadecimal && code >= 97 && code <= 102;
    const upperHex = hexadecimal && code >= 65 && code <= 70;
    if (!decimal && !lowerHex && !upperHex) {
      return false;
    }
  }
  return true;
};
