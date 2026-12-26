/**
 * The values of custom XML parts that content controls are bound to
 * (ECMA-376 Part 1, 17.5.2.6): finding the node a binding names, filling
 * controls from it, and writing it.
 */
import { panic } from "better-result";

import { escapeXmlAttribute, escapeXmlText } from "@stll/docx-core";
import {
  getXmlSourceRange,
  scanStreamingXmlElements,
} from "@stll/docx-core/xml";

import type { RelationshipMap } from "../types/document";
import { itemBefore } from "../utils/listItems";
import { relationshipsPartOf } from "./copiedPackageParts";
import { resolvePackageRelationshipTarget } from "./packageParts";
import { parseRelationships, RELATIONSHIP_TYPES } from "./relsParser";
import { spliceXml } from "./selectiveXmlPatch";
import {
  findAttributeByNamespaceUri,
  findWordprocessingChild,
  getAttributeAnyPrefix,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getTextContent,
  parseBooleanElement,
  parseXmlDocument,
  WORDPROCESSINGML_NAMESPACE_URIS,
  type XmlElement,
} from "./xmlParser";

const STORE_NAMESPACES = new Set([
  "http://schemas.openxmlformats.org/officeDocument/2006/customXml",
  "http://purl.oclc.org/ooxml/officeDocument/customXml",
]);
export const CUSTOM_XML_PREFIX = "customxml/";
const PROPERTIES_TYPES = new Set([
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
  "http://purl.oclc.org/ooxml/officeDocument/relationships/customXmlProps",
]);

// Repeated bindings can expand a small package into many copies of one
// large value. Charge the full store per lookup, including failed searches.
const MAX_BINDING_WORK = 32 * 1024 * 1024;

/** One custom XML part a control can be bound to. */
export type BindingStore = {
  /** The part's path in lower case, as {@link CUSTOM_XML_PREFIX} parts are keyed. */
  path: string;
  xml: string;
  root: XmlElement;
};

/** What a `w:dataBinding` states. */
export type ControlBinding = {
  storeItemId: string;
  xpath: string;
  prefixMappings: string;
};

/**
 * The binding a `w:dataBinding` element states, or `undefined` without a store
 * or path. The element is read from a part or from the markup a control keeps,
 * which leaves its own prefix undeclared.
 */
export const controlBindingOf = (
  element: XmlElement,
): ControlBinding | undefined => {
  const storeItemId = getAttributeAnyPrefix(
    element,
    "storeItemID",
  )?.toLowerCase();
  const xpath = getAttributeAnyPrefix(element, "xpath");
  return storeItemId && xpath
    ? {
        storeItemId,
        xpath,
        prefixMappings: getAttributeAnyPrefix(element, "prefixMappings") ?? "",
      }
    : undefined;
};

/** The one place in a store a binding names. */
export type BoundNode = {
  store: BindingStore;
  /** The element's place among the store's elements, in document order. */
  ordinal: number;
  /** The attribute's name as the store spells it, for a binding to one. */
  attribute?: string;
  value: string;
  /** Equal for two bindings exactly when they name the same place. */
  key: string;
};

// Resolve package relationships only. A duplicate store id is ambiguous.
function storesById(parts: ReadonlyMap<string, string>, rels: RelationshipMap) {
  const stores = new Map<string, BindingStore | null>();
  let remaining = MAX_BINDING_WORK;
  const visited = new Set<string>();
  for (const rel of rels.values()) {
    if (
      rel.type !== RELATIONSHIP_TYPES.customXml ||
      rel.targetMode === "External"
    )
      continue;
    const path = resolvePackageRelationshipTarget(
      rel.target,
      "word/_rels/document.xml.rels",
    );
    if (!path || visited.has(path) || !path.startsWith(CUSTOM_XML_PREFIX))
      continue;
    visited.add(path);
    const xml = parts.get(path);
    const relPath = relationshipsPartOf(path);
    const links = parts.get(relPath);
    if (!xml || !links) continue;
    for (const link of parseRelationships(links).values()) {
      if (!PROPERTIES_TYPES.has(link.type) || link.targetMode === "External")
        continue;
      const target = resolvePackageRelationshipTarget(link.target, relPath);
      const props = target && parts.get(target);
      if (!props) continue;
      remaining -= props.length;
      if (remaining < 0) {
        stores.clear();
        return stores;
      }
      const root = parseXmlDocument(props);
      if (
        !root?.name ||
        !STORE_NAMESPACES.has(root.namespaceUri ?? "") ||
        getLocalName(root.name) !== "datastoreItem"
      )
        continue;
      const id = getAttributeByNamespaceUri(
        root,
        STORE_NAMESPACES,
        "itemID",
      )?.toLowerCase();
      if (id) {
        const data = stores.has(id) ? null : parseXmlDocument(xml);
        stores.set(id, data ? { path, xml, root: data } : null);
      }
      break;
    }
  }
  return stores;
}

type ScalarNode = { element: XmlElement; attribute?: string; value: string };

// Only scalar absolute paths with positional predicates. An unsupported
// expression keeps its authored display rather than selecting a different node.
//
// A name is any run of characters XPath gives no other meaning: it is only
// ever compared with the names of a store that was read as XML.
const NAME = String.raw`[^\s:/@[\]()*'"=<>!|,$&+]+`;
const PREFIX_MAPPING = new RegExp(
  String.raw`xmlns:(${NAME})\s*=\s*(?:"([^"]+)"|'([^']+)')`,
  "gu",
);
const STEP = new RegExp(
  String.raw`^(@)?(?:(${NAME}):)?(${NAME})(?:\[([1-9]\d*)\])?$`,
  "u",
);

const scalarNode = (
  root: XmlElement,
  { xpath, prefixMappings }: ControlBinding,
): ScalarNode | undefined => {
  if (!xpath.startsWith("/") || xpath.length > 4096) return undefined;
  const prefixes = new Map<string, string>();
  for (const match of prefixMappings.matchAll(PREFIX_MAPPING)) {
    const [, prefix, double, single] = match;
    if (prefix && (double || single))
      prefixes.set(prefix, double ?? single ?? "");
  }
  let node: XmlElement = { elements: [root] };
  const steps = xpath.slice(1).split("/");
  for (const [i, step] of steps.entries()) {
    if (step === "text()" && i > 0 && i === steps.length - 1) break;
    const parts = STEP.exec(step);
    if (!parts) return undefined;
    const [, attribute, prefix, name, position] = parts;
    if (!name) return undefined;
    const uri = prefix ? prefixes.get(prefix) : "";
    if (uri === undefined) return undefined;
    if (attribute) {
      if (i === 0 || i !== steps.length - 1 || position) return undefined;
      if (uri) {
        const found = findAttributeByNamespaceUri(node, new Set([uri]), name);
        return found === null
          ? undefined
          : { element: node, attribute: found.name, value: found.value };
      }
      const value = node.attributes?.[name];
      return typeof value === "string" || typeof value === "number"
        ? { element: node, attribute: name, value: String(value) }
        : undefined;
    }
    const matches = getChildElements(node).filter(
      (child) =>
        child.name &&
        getLocalName(child.name) === name &&
        (child.namespaceUri ?? "") === uri,
    );
    const next = itemBefore(matches, Number(position ?? 1));
    if (!next) return undefined;
    node = next;
  }
  if (getChildElements(node).length > 0) return undefined;
  return { element: node, value: getTextContent(node) };
};

/** Every element of a store in document order. */
const elementsOf = (root: XmlElement): XmlElement[] => {
  const elements: XmlElement[] = [];
  const pending = [root];
  for (let node = pending.pop(); node !== undefined; node = pending.pop()) {
    elements.push(node);
    for (const child of getChildElements(node).toReversed())
      pending.push(child);
  }
  return elements;
};

type AttributeSpans = ReadonlyMap<string, { start: number; end: number }>;

/** One element as a store's text spells it. */
type ScannedElement = {
  start: number;
  end: number;
  attributes: AttributeSpans;
};

/** How many elements a store has, and the one at `ordinal`. */
const scanStore = (xml: string, ordinal?: number) => {
  let count = 0;
  let wanted: { element: XmlElement; attributes: AttributeSpans } | undefined;
  const { status } = scanStreamingXmlElements(
    xml,
    ({ element, attributeValueSpans, trackSourceRange }) => {
      if (count === ordinal) {
        trackSourceRange();
        wanted = { element, attributes: attributeValueSpans };
      }
      count += 1;
    },
  );
  if (status !== "scanned") return undefined;
  const range = wanted && getXmlSourceRange(wanted.element);
  const scanned: ScannedElement | undefined = wanted &&
    range && { ...range, attributes: wanted.attributes };
  return { count, scanned };
};

/**
 * Finds the node a binding names. Filling controls from their stores on open
 * and writing an edited control back on save both go through here, so neither
 * resolves a binding the other cannot: a store whose text cannot be edited in
 * place gives no node to either.
 */
export const createBindingResolver = (
  parts: ReadonlyMap<string, string>,
  rels: RelationshipMap,
): ((binding: ControlBinding) => BoundNode | undefined) => {
  let stores: ReturnType<typeof storesById> | undefined;
  let remaining = MAX_BINDING_WORK;
  const ordinals = new Map<
    BindingStore,
    ReadonlyMap<XmlElement, number> | undefined
  >();
  const ordinalsOf = (store: BindingStore) => {
    if (!ordinals.has(store)) {
      const elements = elementsOf(store.root);
      ordinals.set(
        store,
        scanStore(store.xml)?.count === elements.length
          ? new Map(elements.map((element, index) => [element, index]))
          : undefined,
      );
    }
    return ordinals.get(store);
  };
  return (binding) => {
    stores ??= storesById(parts, rels);
    const store = stores.get(binding.storeItemId);
    if (!store) return undefined;
    remaining -= store.xml.length;
    if (remaining < 0) return undefined;
    const found = scalarNode(store.root, binding);
    if (found === undefined) return undefined;
    const ordinal = ordinalsOf(store)?.get(found.element);
    if (ordinal === undefined) return undefined;
    const { attribute, value } = found;
    return {
      store,
      ordinal,
      ...(attribute === undefined ? {} : { attribute }),
      value,
      key: `${store.path} ${ordinal} ${attribute ?? ""}`,
    };
  };
};

const START_TAG = /^<([^\s/>]+)(?:[^"'>]|"[^"]*"|'[^']*')*>/u;

/**
 * A store's text with the value of one node replaced and every other
 * character as it was. `node` was resolved on this store, or on it before
 * other values were written: a value adds and removes no element.
 */
export const storeWithValue = (
  xml: string,
  { ordinal, attribute }: Pick<BoundNode, "ordinal" | "attribute">,
  value: string,
): string => {
  const scanned = scanStore(xml, ordinal)?.scanned;
  if (scanned === undefined)
    return panic("A resolved store node must stand in its store.");
  const replaced = (start: number, end: number, newXml: string) =>
    spliceXml(xml, [{ start, end, newXml }]) ??
    panic("A value cannot unbalance the markup around it.");
  if (attribute !== undefined) {
    const span = scanned.attributes.get(attribute);
    if (span === undefined)
      return panic("A resolved store attribute must stand on its element.");
    return replaced(span.start, span.end, escapeXmlAttribute(value));
  }
  const { start, end } = scanned;
  const element = xml.slice(start, end);
  const [startTag = "", name = ""] = START_TAG.exec(element) ?? [];
  if (startTag.endsWith("/>"))
    return value === ""
      ? xml
      : replaced(
          start,
          end,
          `${startTag.replace(/\/>$/u, ">")}${escapeXmlText(value)}</${name}>`,
        );
  return replaced(
    start + startTag.length,
    start + element.lastIndexOf("</"),
    escapeXmlText(value),
  );
};

const isWord = (node: XmlElement, name: string) =>
  node.name !== undefined &&
  getLocalName(node.name) === name &&
  WORDPROCESSINGML_NAMESPACE_URIS.has(node.namespaceUri ?? "");

const TRACKED_CHANGES = ["ins", "moveTo", "del", "moveFrom"];

/** Whether an element is a pending tracked change, a table row's or cell's too. */
const isTrackedChange = (element: XmlElement): boolean => {
  if (TRACKED_CHANGES.some((name) => isWord(element, name))) return true;
  if (isWord(element, "tr")) {
    const properties = findWordprocessingChild(element, "trPr");
    return ["ins", "del"].some((name) =>
      findWordprocessingChild(properties, name),
    );
  }
  if (!isWord(element, "tc")) return false;
  const properties = findWordprocessingChild(element, "tcPr");
  return ["cellIns", "cellDel"].some((name) =>
    findWordprocessingChild(properties, name),
  );
};

/**
 * The text elements of a control a store may fill: plain runs of text, in the
 * line, in one paragraph or in the one paragraph of a table cell. Anything
 * else a control holds (a change, a marker, a break) is content its store does
 * not state, so it stays.
 */
const fillableTexts = (control: XmlElement): XmlElement[] | undefined => {
  const inside = findWordprocessingChild(control, "sdtContent");
  const [cell, ...others] = getChildElements(inside);
  if (cell !== undefined && isTrackedChange(cell)) return undefined;
  const content =
    cell !== undefined && others.length === 0 && isWord(cell, "tc")
      ? cell
      : inside;
  const children = getChildElements(content).filter(
    (el) => !isWord(el, "tcPr"),
  );
  const paragraph = findWordprocessingChild(content, "p");
  if (paragraph && children.length !== 1) return undefined;
  const runs = paragraph
    ? getChildElements(paragraph).filter((el) => !isWord(el, "pPr"))
    : children;
  if (!runs.every((el) => isWord(el, "r"))) return undefined;
  const texts = runs
    .flatMap(getChildElements)
    .filter((el) => !isWord(el, "rPr"));
  return texts.length > 0 && texts.every((el) => isWord(el, "t"))
    ? texts
    : undefined;
};

/**
 * Take the mark of a prompt off a control its store fills. A control of whole
 * paragraphs keeps it, turned off: its paragraphs can be written without it,
 * so a save has to see that its part still marks it.
 */
const markFilled = (control: XmlElement, placeholder: XmlElement): void => {
  const properties = findWordprocessingChild(control, "sdtPr");
  const content = findWordprocessingChild(control, "sdtContent");
  const isInline = getChildElements(content).every((el) => isWord(el, "r"));
  if (properties?.elements)
    properties.elements = properties.elements.flatMap((child) => {
      if (child !== placeholder) return [child];
      return isInline ? [] : [{ ...child, attributes: { "w:val": "0" } }];
    });
};

/**
 * Gives each bound plain text control of a story the value its store holds.
 * A control already showing it keeps its runs, with their formatting.
 */
export const createBoundControlRefresh = (
  parts: ReadonlyMap<string, string>,
  rels: RelationshipMap,
): ((story: XmlElement) => void) => {
  const resolve = createBindingResolver(parts, rels);
  return (story) => {
    const pending = [story];
    for (let node = pending.pop(); node !== undefined; node = pending.pop()) {
      // What a pending tracked change holds is a reviewer's to keep.
      if (isTrackedChange(node)) continue;
      for (const child of getChildElements(node)) pending.push(child);
      if (!isWord(node, "sdt")) continue;
      const properties = findWordprocessingChild(node, "sdtPr");
      const bindingElement = findWordprocessingChild(properties, "dataBinding");
      if (!bindingElement || !findWordprocessingChild(properties, "text"))
        continue;
      const binding = controlBindingOf(bindingElement);
      const texts = binding && fillableTexts(node);
      if (!texts) continue;
      const value = resolve(binding)?.value;
      if (value === undefined) continue;
      const mark = findWordprocessingChild(properties, "showingPlcHdr");
      const placeholder = parseBooleanElement(mark) ? mark : undefined;
      const shown = placeholder ? "" : texts.map(getTextContent).join("");
      if (shown === value) continue;
      if (placeholder) markFilled(node, placeholder);
      for (const [i, text] of texts.entries())
        text.elements = [{ type: "text", text: i === 0 ? value : "" }];
    }
  };
};
