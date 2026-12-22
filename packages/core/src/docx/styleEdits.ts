import { getXmlSourceRange } from "@stll/docx-core/xml";

import type { Style } from "../types/document";
import { CONTAINER_CHILDREN as order } from "./containerChildren.gen";
import {
  serializeStyle,
  STYLE_CHILD_ORDER,
} from "./serializer/stylesSerializer";
import { captureVerbatimXml } from "./verbatimCapture";
import {
  cloneElement,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespacePrefix,
  getNamespaceUri,
  OOXML_NAMESPACE_SCOPE,
  parseXml,
  resolveAttributeNamespaceUri,
  WORDPROCESSINGML_NAMESPACE_URIS as word,
  type XmlElement,
} from "./xmlParser";

const sides = [
  "top",
  "left",
  "bottom",
  "right",
  "insideH",
  "insideV",
  "tl2br",
  "tr2bl",
];
const containers = new Map<string, readonly string[]>([
  ["style", STYLE_CHILD_ORDER],
  ["tblStylePr", STYLE_CHILD_ORDER],
  ["pPr", order["paragraph-properties"]],
  ["rPr", order["run-properties"]],
  ["tblPr", order["table-properties"]],
  ["trPr", order["row-properties"]],
  ["tcPr", order["cell-properties"]],
  ["pBdr", [...sides, "between", "bar"]],
  ["tblBorders", sides],
  ["tcBorders", sides],
  ["tabs", ["tab"]],
  ["numPr", ["ilvl", "numId", "numberingChange", "ins"]],
  ["tcMar", sides],
  ["tblCellMar", sides],
]);

const expanded = (uri: string | undefined, name: string) =>
  word.has(uri ?? "") ? getLocalName(name) : `{${uri}}${getLocalName(name)}`;
const nameOf = (node: XmlElement) =>
  expanded(getNamespaceUri(node), node.name ?? "");
const keyOf = (node: XmlElement) => {
  const name = nameOf(node);
  if (name === "tblStylePr")
    return name + ":" + getAttributeByNamespaceUri(node, word, "type");
  if (name === "tab")
    return name + ":" + getAttributeByNamespaceUri(node, word, "pos");
  return name;
};
const attrs = (node?: XmlElement) =>
  new Map(
    (node ? Object.entries(node.attributes ?? {}) : []).map(
      ([name, value]) =>
        [
          expanded(node && resolveAttributeNamespaceUri(node, name), name),
          { name, value },
        ] as const,
    ),
  );
const rendered = (node?: XmlElement) => (node ? captureVerbatimXml(node) : "");

type StyleEdit = {
  source: XmlElement;
  xml: string;
  before: Style;
  after: Style;
  fragment: (xml: string) => string;
  fail: (reason: string) => never;
};
type Nodes = {
  own?: XmlElement | undefined;
  prior: XmlElement | undefined;
  next: XmlElement | undefined;
};

/**
 * Compare resolved serializations one element at a time. A changed element
 * states its complete value (including inherited attributes such as lineRule).
 * Its siblings remain authored or inherited exactly as before. Removing a
 * declaration restores inheritance, only explicit off values turn it off.
 */
export const editedStyle = ({
  source,
  xml,
  before,
  after,
  fragment,
  fail,
}: StyleEdit) => {
  const model = (style: Style) =>
    getChildElements(
      parseXml(serializeStyle(style, "resolved"), OOXML_NAMESPACE_SCOPE),
    ).at(0) ?? fail("Cannot read the serialized style");
  const raw = (node?: XmlElement) => {
    if (!node) return "";
    const range =
      getXmlSourceRange(node) ?? fail("Cannot locate a style child");
    return xml.slice(range.start, range.end);
  };
  const patch = ({ own, prior, next }: Nodes): string => {
    const original = raw(own);
    if (rendered(prior) === rendered(next)) return original;
    const node = next ?? prior ?? fail("Missing style element");
    const key = nameOf(node);
    const sequence = containers.get(key);
    if (!next && (!sequence || key === "tblStylePr")) return "";
    if (!sequence && !own) return fragment(rendered(next));
    const previous = attrs(prior);
    const written = attrs(next);
    const kept = attrs(own);
    const prefix = getNamespacePrefix(own?.name ?? "");
    for (const name of new Set([...previous.keys(), ...written.keys()])) {
      const value = written.get(name);
      if (sequence && own && previous.get(name)?.value === value?.value)
        continue;
      if (value)
        kept.set(name, {
          name:
            kept.get(name)?.name ??
            (prefix && name === getLocalName(value.name)
              ? `${prefix}:${name}`
              : value.name),
          value: value.value,
        });
      else kept.delete(name);
    }
    const attributes = Object.fromEntries(
      [...kept.values()].map(({ name, value }) => [name, value]),
    );
    const children = getChildElements(own).map((child) => ({
      source: child,
      key: keyOf(child),
      rank: nameOf(child),
      text: raw(child),
    }));
    const indexed = (parent?: XmlElement) =>
      new Map(
        getChildElements(parent).map((child) => [keyOf(child), child] as const),
      );
    const earlier = indexed(prior);
    const later = indexed(next);
    const rank = (name: string) => {
      const index = sequence?.indexOf(name) ?? -1;
      return index < 0 ? Infinity : index;
    };
    let changed = false;
    for (const id of new Set([...earlier.keys(), ...later.keys()])) {
      const match = children.find((child) => child.key === id);
      const old = earlier.get(id);
      const current = later.get(id);
      const text = sequence
        ? patch({ own: match?.source, prior: old, next: current })
        : rendered(current);
      if (text === (match?.text ?? "")) continue;
      changed = true;
      if (match) {
        match.text = text;
        continue;
      }
      if (!current || !text) continue;
      const local = nameOf(current);
      const at = children.findIndex((child) => rank(child.rank) > rank(local));
      children.splice(at < 0 ? children.length : at, 0, {
        source: current,
        key: id,
        rank: local,
        text,
      });
    }
    if (
      !changed &&
      JSON.stringify(attributes) === JSON.stringify(own?.attributes ?? {})
    )
      return original;
    const body = children.map((child) => child.text).join("");
    if (sequence && !body && !own) return "";
    const base = own ?? node;
    const empty = captureVerbatimXml(
      cloneElement(base, { attributes, elements: [] }),
    );
    const result = body
      ? empty.slice(0, -2) + ">" + body + "</" + base.name + ">"
      : empty;
    return own ? result : fragment(result);
  };
  return patch({ own: source, prior: model(before), next: model(after) });
};
