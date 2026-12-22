import { getXmlSourceRange } from "@stll/docx-core/xml";

import { CONTAINER_CHILDREN as order } from "./containerChildren.gen";
import { STYLE_CHILD_ORDER } from "./serializer/stylesSerializer";
import { physicalStyleName } from "./strictNames";
import { captureInPlaceXml as render, inSourceScope } from "./verbatimCapture";
import {
  cloneElement,
  getAttributeByNamespaceUri,
  getChildElements,
  getLocalName,
  getNamespaceUri,
  parseNumericAttribute,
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
  ["docDefaults", ["rPrDefault", "pPrDefault"]],
  ["rPrDefault", ["rPr"]],
  ["pPrDefault", ["pPr"]],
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
  node.namespaceUri === undefined && !node.name?.includes(":")
    ? (node.name ?? "")
    : expanded(getNamespaceUri(node), node.name ?? "");
const keyOf = (node: XmlElement, parent: string) => {
  const name = physicalStyleName(parent, nameOf(node));
  if (name === "tblStylePr")
    return name + ":" + getAttributeByNamespaceUri(node, word, "type");
  if (name === "tab")
    return name + ":" + parseNumericAttribute(node, "w", "pos");
  return name;
};
const attrs = (node?: XmlElement) =>
  new Map(
    (node ? Object.entries(node.attributes ?? {}) : []).map(
      ([name, value]) =>
        [
          name === "xmlns" ||
          name.startsWith("xmlns:") ||
          (!node?.namespaceUri && !name.includes(":"))
            ? name
            : physicalStyleName(
                node && nameOf(node) === "ind" ? "ind" : "",
                expanded(
                  node && resolveAttributeNamespaceUri(node, name),
                  name,
                ),
              ),
          { name, value },
        ] as const,
    ),
  );
const rendered = (node?: XmlElement) => (node ? render(node) : "");

// Only these leaves merge by attribute. Keep each choice and its unit together.
const addedLeaf = (next: XmlElement, prior: XmlElement) => {
  const key = nameOf(next);
  if (!["spacing", "ind", "framePr", "rFonts"].includes(key)) return next;
  const group = (name: string) => {
    if (key === "spacing" && name === "lineRule") return "line";
    if (key === "ind" && name === "hanging") return "firstLine";
    return key === "rFonts" ? name.replace(/theme$/i, "") : name;
  };
  const earlier = attrs(prior);
  const later = attrs(next);
  const changed = new Set<string>();
  for (const name of new Set([...earlier.keys(), ...later.keys()]))
    if (earlier.get(name)?.value !== later.get(name)?.value)
      changed.add(group(name));
  const attributes = Object.fromEntries(
    [...later]
      .filter(([name]) => changed.has(group(name)))
      .map(([, attr]) => [attr.name, attr.value]),
  );
  return Object.keys(attributes).length
    ? cloneElement(next, { attributes })
    : undefined;
};

type StyleEdit = (
  | { source: XmlElement; xml: string; root?: never }
  | { root: XmlElement; source?: never; xml?: never }
) & {
  before: XmlElement;
  after: XmlElement;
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
  root,
  xml,
  before,
  after,
  fail,
}: StyleEdit) => {
  const raw = (node?: XmlElement) => {
    if (!node || xml === undefined) return "";
    const range =
      getXmlSourceRange(node) ?? fail("Cannot locate a style child");
    return xml.slice(range.start, range.end);
  };
  const patch = ({ own, prior, next }: Nodes, parent: XmlElement): string => {
    const original = raw(own);
    if (rendered(prior) === rendered(next)) return original;
    const node = next ?? prior ?? fail("Missing style element");
    const key = nameOf(node);
    const sequence = containers.get(key);
    if (!next && (!own || !sequence || key === "tblStylePr")) return "";
    const target = own ?? parent;
    if (!sequence && !own) {
      const leaf = root && prior && next ? addedLeaf(next, prior) : node;
      return leaf ? render(inSourceScope(leaf, target)) : "";
    }
    const previous = attrs(prior);
    const bound =
      next && inSourceScope(cloneElement(next, { elements: [] }), target);
    const written = attrs(bound);
    const scope = own ?? bound ?? parent;
    const kept = attrs(own);

    for (const name of new Set([...previous.keys(), ...written.keys()])) {
      const value = written.get(name);
      if (sequence && own && previous.get(name)?.value === value?.value)
        continue;
      if (value)
        kept.set(name, {
          name: kept.get(name)?.name ?? value.name,
          value: value.value,
        });
      else kept.delete(name);
    }
    // Readers with a local-name fallback must see modeled attributes before
    // extensions that happen to use the same local name.
    const attributes = Object.fromEntries(
      [...new Set([...written.keys(), ...kept.keys()])].flatMap((id) => {
        const attr = kept.get(id);
        return attr ? [[attr.name, attr.value] as const] : [];
      }),
    );
    const children = getChildElements(own).map((child) => ({
      source: child,
      key: keyOf(child, key),
      rank: physicalStyleName(key, nameOf(child)),
      text: raw(child),
    }));
    const indexed = (container?: XmlElement) =>
      Map.groupBy(getChildElements(container), (child) => keyOf(child, key));
    const earlier = indexed(prior);
    const later = indexed(next);
    const rank = (name: string) => {
      const index = sequence?.indexOf(name) ?? -1;
      return index < 0 ? Infinity : index;
    };
    let changed = false;
    for (const id of new Set([...earlier.keys(), ...later.keys()])) {
      const old = earlier.get(id) ?? [];
      const updated = later.get(id) ?? [];
      // A captured extension omitted from a rebuilt model still belongs to the source.
      if (!updated.length && id.startsWith("{")) continue;
      const matches = children.filter((child) => child.key === id);
      for (let i = 0; i < Math.max(old.length, updated.length); i++) {
        const current = updated.at(i);
        const previousChild = old.at(i);
        if (rendered(previousChild) === rendered(current)) continue;
        const match = matches.at(i);
        if (i === 0 && old.length === 1 && matches.length > 1) {
          for (const copy of matches.slice(1)) copy.text = "";
          changed ||= matches.length > 1;
        }
        let text = "";
        if (sequence)
          text = patch(
            { own: match?.source, prior: previousChild, next: current },
            scope,
          );
        else if (current) text = render(inSourceScope(current, scope));
        if (text === (match?.text ?? "")) continue;
        changed = true;
        if (match) {
          match.text = text;
          continue;
        }
        if (!current || !text) continue;
        const local = nameOf(current);
        const at = children.findIndex(
          (child) =>
            rank(child.rank) !== Infinity && rank(child.rank) > rank(local),
        );
        children.splice(at < 0 ? children.length : at, 0, {
          source: current,
          key: id,
          rank: local,
          text,
        });
      }
    }
    if (
      !changed &&
      JSON.stringify(attributes) === JSON.stringify(own?.attributes ?? {})
    )
      return original;
    const body = children.map((child) => child.text).join("");
    if (sequence && !body && !Object.keys(attributes).length) return "";
    const empty = render(cloneElement(scope, { attributes, elements: [] }));
    return body
      ? empty.slice(0, -2) + ">" + body + "</" + scope.name + ">"
      : empty;
  };
  if (source) return patch({ own: source, prior: before, next: after }, source);
  // A resolved addition cannot distinguish an explicit equal value from
  // inheritance. Keep only the parent's formatting as the comparison base,
  // since style identity, links and flags are always the child's own.
  const inherited = cloneElement(before, {
    attributes: {},
    elements: getChildElements(before).filter((child) =>
      containers.has(nameOf(child)),
    ),
  });
  return patch({ prior: inherited, next: after }, root);
};
