/** Independent predictions for plain text controls bound to simple XML leaves. */
import type { Operation } from "./operations.ts";
import {
  isW,
  parseXml,
  wAttr,
  wKid,
  type XmlNode,
} from "./structure-signature.js";

type Parts = ReadonlyMap<string, Uint8Array>;
const decode = (parts: Parts, path: string) =>
  new TextDecoder("utf-8", { ignoreBOM: true }).decode(parts.get(path));
const DS = "http://schemas.openxmlformats.org/officeDocument/2006/customXml";
const PARA = "http://schemas.microsoft.com/office/word/2010/wordml:paraId";

type Control = {
  key: string;
  store: string;
  path: string;
  id: string | undefined;
  content: XmlNode;
};
const controls = (xml: string) => {
  const result: Control[] = [];
  const visit = (node: XmlNode, paragraph?: XmlNode) => {
    if (isW(node, "p")) paragraph = node;
    if (isW(node, "sdt")) {
      const props = wKid(node, "sdtPr");
      const binding = wKid(props, "dataBinding");
      const store = wAttr(binding, "storeItemID");
      const path = wAttr(binding, "xpath");
      const content = wKid(node, "sdtContent");
      if (
        store &&
        path &&
        content &&
        wKid(props, "text") &&
        !wAttr(binding, "prefixMappings") &&
        /^(?:\/[a-zA-Z_][\w.-]*(?:\[[1-9]\d*\])?)+$/u.test(path)
      ) {
        const id = (paragraph ?? wKid(content, "p"))?.attrs.get(PARA);
        result.push({
          key: JSON.stringify([store, path]),
          store,
          path,
          id,
          content,
        });
      }
    }
    for (const kid of node.kids) visit(kid, paragraph);
  };
  visit(parseXml(xml));
  return result;
};

const leaf = (parts: Parts, { store, path }: Control) => {
  for (const name of parts.keys()) {
    if (!/^customXml\/item\d+\.xml$/u.test(name)) continue;
    const rels = parseXml(
      decode(parts, name.replace("customXml/", "customXml/_rels/") + ".rels"),
    );
    const target = rels.kids[0]?.kids
      .find(
        (rel) =>
          rel.tag === "Relationship" &&
          rel.attrs.get("Type") ===
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
      )
      ?.attrs.get("Target");
    if (!target || !/^itemProps\d+\.xml$/u.test(target)) continue;
    const props = parseXml(decode(parts, "customXml/" + target)).kids[0];
    if (
      props?.ns !== DS ||
      props.tag !== "datastoreItem" ||
      props.attrs.get(DS + ":itemID") !== store
    )
      continue;
    const xml = decode(parts, name);
    let node = parseXml(xml);
    for (const step of path.slice(1).split("/")) {
      const [tag, index] = step.split("[");
      const matches = node.kids.filter(
        (child) => child.tag === tag && !child.namespaceUri,
      );
      if (index === undefined && matches.length !== 1) return;
      const next: XmlNode | undefined =
        matches[index === undefined ? 0 : Number.parseInt(index, 10) - 1];
      if (!next) return;
      node = next;
    }
    if (
      node.kids.length ||
      xml.slice(node.start, node.end) !==
        "<" + node.tag + ">" + node.text + "</" + node.tag + ">"
    )
      return;
    const start = node.start + node.tag.length + 2;
    return { name, value: node.text, xml, start };
  }
  return undefined;
};

const simpleText = (content: XmlNode) => {
  const run =
    content.kids.length === 1 && isW(content.kids[0]!, "p")
      ? content.kids[0]!
      : content;
  if (run.kids.length !== 1 || !isW(run.kids[0]!, "r")) return;
  const children = run.kids[0]!.kids.filter((kid) => !isW(kid, "rPr"));
  if (children.length === 1 && isW(children[0]!, "t")) return children[0];
  return undefined;
};

export const onlyBoundValueChanged = (
  before: Parts,
  after: Parts,
  name: string,
  operation: Operation,
) => {
  if (
    operation.type !== "replaceInBlock" &&
    operation.type !== "insertAfterBlock"
  )
    return false;
  const old = controls(decode(before, "word/document.xml"));
  const current = controls(decode(after, "word/document.xml"));
  const index = current.findIndex((c) => c.id === operation["blockId"]);
  const control = old[index];
  if (
    !control ||
    control.key !== current[index]?.key ||
    (control.id && control.id !== operation["blockId"])
  )
    return false;
  const data = leaf(before, control);
  if (!data || data.name !== name) return false;
  const { xml, start, value } = data;
  const replacement =
    operation.type === "replaceInBlock"
      ? value.replace(String(operation["find"]), () =>
          String(operation["replace"]),
        )
      : value + "\n" + String(operation["text"]);
  if (/[<&]/u.test(replacement)) return false;
  return (
    xml.slice(0, start) + replacement + xml.slice(start + value.length) ===
    decode(after, name)
  );
};

/** Permit only a stale single-run display refreshed from the same unchanged leaf. */
export const refreshedDisplay = (original: Parts, after: Parts) => {
  let xml = decode(original, "word/document.xml");
  const before = controls(xml);
  const current = controls(decode(after, "word/document.xml"));
  if (!before.length || before.length !== current.length) return;
  let changed = false;
  for (const [index, control] of [...before.entries()].reverse()) {
    const other = current[index];
    if (!other || other.key !== control.key) return;
    const text = simpleText(control.content);
    if (!text) continue;
    const data = leaf(original, control);
    if (
      !data ||
      data.value === text.text ||
      data.value !== leaf(after, other)?.value
    )
      continue;
    const open = xml.indexOf(">", text.start) + 1;
    const close = xml.lastIndexOf("</", text.end - 1);
    if (close < open) continue;
    xml = xml.slice(0, open) + data.value + xml.slice(close);
    changed = true;
  }
  return changed ? xml : undefined;
};

export const repeatedDisplays = (xml: string, operation: Operation) => {
  const updates = new Map<string, { before: string; after: string }>();
  const find = operation["find"];
  if (
    operation.type !== "replaceInBlock" ||
    typeof find !== "string" ||
    !find ||
    !xml.includes("dataBinding")
  )
    return updates;
  const all = controls(xml);
  const targets = all.filter(
    (c) =>
      c.id === operation["blockId"] &&
      simpleText(c.content)?.text.includes(find),
  );
  const target = targets[0];
  if (!target || targets.length !== 1) return updates;
  const before = simpleText(target.content)?.text;
  if (!before) return updates;
  for (const c of all) {
    if (
      c.id &&
      c.id !== target.id &&
      c.key === target.key &&
      simpleText(c.content)?.text === before
    )
      updates.set(c.id, {
        before,
        after: before.replace(find, () => String(operation["replace"])),
      });
  }
  return updates;
};
