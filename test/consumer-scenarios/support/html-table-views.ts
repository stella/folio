import { readXml, type XmlElement } from "@stll/docx-core/xml";

import type { BlockView } from "./readers.ts";

const HTML_CELL_INLINE_TAGS = new Set([
  "a",
  "strong",
  "em",
  "u",
  "sup",
  "sub",
  "ins",
  "del",
  "span",
  "p",
]);

/** HTML's void elements this oracle meets, written without an end tag. */
const VOID_ELEMENT = /<(br|img)(\s[^<>]*?)?\s*\/?>/gu;

/** The five XML entities; every other reference stays as written. */
const decodeBuiltInEntities = (text: string): string =>
  text.replace(/&(amp|lt|gt|quot|apos);/gu, (_, name: string) => {
    switch (name) {
      case "amp":
        return "&";
      case "lt":
        return "<";
      case "gt":
        return ">";
      case "quot":
        return '"';
      default:
        return "'";
    }
  });

/**
 * A cell's blocks in document order, as a reader lists them: its text up to
 * a nested table, that table's blocks, then its text after it. Text runs
 * collect into `pending`; a nested table flushes them into `views` first.
 */
const htmlCellViews = (
  nodes: readonly XmlElement[],
  views: BlockView[],
  pending: string[],
): void => {
  for (const node of nodes) {
    if (node.type === "text") {
      pending.push(decodeBuiltInEntities(String(node.text ?? "")));
      continue;
    }
    const tag = node.name ?? "";
    if (tag === "img") continue;
    if (tag === "br") {
      pending.push("\n");
      continue;
    }
    if (tag === "table") {
      flushCellText(views, pending);
      views.push(...tableViews(node.elements ?? []));
      continue;
    }
    if (!HTML_CELL_INLINE_TAGS.has(tag)) {
      throw new Error(`Unsupported HTML table cell tag: ${tag}`);
    }
    htmlCellViews(node.elements ?? [], views, pending);
  }
};

const flushCellText = (views: BlockView[], pending: string[]): void => {
  const text = pending.join("").trim();
  pending.length = 0;
  if (text.length > 0) views.push({ text, kind: "paragraph" });
};

/** The blocks a table's rows hold, cell by cell. */
const tableViews = (nodes: readonly XmlElement[]): BlockView[] => {
  const views: BlockView[] = [];
  for (const node of nodes) {
    if (node.type === "text") {
      if (String(node.text ?? "").trim().length > 0) {
        throw new Error("Unexpected text outside an HTML table cell");
      }
      continue;
    }
    const tag = node.name ?? "";
    if (tag === "table" || tag === "thead" || tag === "tbody" || tag === "tr") {
      views.push(...tableViews(node.elements ?? []));
      continue;
    }
    if (tag === "th" || tag === "td") {
      const pending: string[] = [];
      htmlCellViews(node.elements ?? [], views, pending);
      flushCellText(views, pending);
      continue;
    }
    throw new Error(`Unsupported HTML table tag: ${tag}`);
  }
  return views;
};

export const htmlTableViews = (html: string): BlockView[] => {
  // Raw references: the oracle decodes only XML's five, so an HTML name such
  // as `&nbsp;` stays literal text rather than becoming a character.
  const read = readXml(html.replace(VOID_ELEMENT, "<$1$2/>"), {
    conformance: "tolerant",
    references: "raw",
  });
  if (read.status === "rejected") {
    throw new Error(`Malformed HTML table: ${read.reason}`);
  }
  const elements = read.value.elements ?? [];
  if (!elements.some((node) => node.type !== "text" && node.name === "table"))
    throw new Error("Markdown HTML block has no table");
  return tableViews(elements);
};
