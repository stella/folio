/**
 * The page number of a source's header or footer content, left out where
 * the template's own header or footer already numbers the same pages.
 *
 * A page number is a PAGE field. Its phrase is the part of the paragraph
 * between tabs or line breaks that holds it: "Page 2 of 7", "Stránka 2 z
 * 28", "2 / 5", "- 2 -". A phrase made of nothing but the number, a short
 * word before or after it, and a total of pages (NUMPAGES, SECTIONPAGES or
 * typed digits) goes as a whole; elsewhere only the PAGE field goes and the
 * text beside it stays. A paragraph left with no text, field or object goes
 * too (in a table cell it stays, empty).
 */
import { cloneElement, type XmlElement } from "../../xmlParser";
import { wAttr, wName } from "./xml";

/** Inline elements whose runs belong to the paragraph that holds them. */
const INLINE_CONTAINERS: ReadonlySet<string> = new Set([
  "hyperlink",
  "sdt",
  "sdtContent",
  "smartTag",
  "customXml",
  "ins",
  "dir",
  "bdo",
]);

/** Block containers whose paragraphs a table cell does not hold: what
 *  empties them can go. */
const WRAPPERS: ReadonlySet<string> = new Set([
  "sdt",
  "sdtContent",
  "customXml",
]);
/** Table containers: a cell keeps its paragraphs. */
const TABLE_PARTS: ReadonlySet<string> = new Set(["tbl", "tr", "tc"]);

const BREAKS: ReadonlySet<string> = new Set(["tab", "ptab", "br", "cr"]);

/** Run content that shows nothing on its own. */
const SILENT: ReadonlySet<string> = new Set([
  "rPr",
  "lastRenderedPageBreak",
  "bookmarkStart",
  "bookmarkEnd",
]);

type Token =
  | { kind: "text"; text: string; nodes: XmlElement[] }
  | { kind: "break"; nodes: XmlElement[] }
  | { kind: "field"; code: string; nodes: XmlElement[] }
  | { kind: "other"; nodes: XmlElement[] };

const fieldCode = (instruction: string): string =>
  /^\s*(?<name>[A-Za-z]+)/u
    .exec(instruction)
    ?.groups?.["name"]?.toUpperCase() ?? "";

const textOf = (element: XmlElement): string =>
  (element.elements ?? [])
    .map((child) => (child.type === "text" ? String(child.text ?? "") : ""))
    .join("");

/** The paragraph's content in order: texts, breaks, whole fields, objects. */
const tokensOf = (paragraph: XmlElement): Token[] => {
  const tokens: Token[] = [];
  type OpenField = { instruction: string; nodes: XmlElement[] };
  const open: { field: OpenField | null; depth: number } = {
    field: null,
    depth: 0,
  };
  const atom = (node: XmlElement): void => {
    const name = wName(node);
    if (name === "fldChar") {
      const type = wAttr(node, "fldCharType");
      if (type === "begin") {
        if (open.depth === 0) {
          open.field = { instruction: "", nodes: [] };
        }
        open.depth += 1;
      }
      open.field?.nodes.push(node);
      if (type === "end" && open.depth > 0) {
        open.depth -= 1;
        if (open.depth === 0 && open.field !== null) {
          tokens.push({
            kind: "field",
            code: fieldCode(open.field.instruction),
            nodes: open.field.nodes,
          });
          open.field = null;
        }
      }
      return;
    }
    if (open.field !== null) {
      if (name === "instrText" && open.depth === 1) {
        open.field.instruction += textOf(node);
      }
      open.field.nodes.push(node);
      return;
    }
    if (name !== null && SILENT.has(name)) {
      return;
    }
    if (name === "t") {
      tokens.push({ kind: "text", text: textOf(node), nodes: [node] });
    } else if (name !== null && BREAKS.has(name)) {
      tokens.push({ kind: "break", nodes: [node] });
    } else if (name === "noBreakHyphen" || name === "softHyphen") {
      tokens.push({ kind: "text", text: "-", nodes: [node] });
    } else {
      tokens.push({ kind: "other", nodes: [node] });
    }
  };
  const walk = (element: XmlElement): void => {
    for (const child of element.elements ?? []) {
      if (child.type !== "element") {
        continue;
      }
      const name = wName(child);
      if (name === "r") {
        for (const node of child.elements ?? []) {
          if (node.type === "element") {
            atom(node);
          }
        }
      } else if (name === "fldSimple" && open.field === null) {
        tokens.push({
          kind: "field",
          code: fieldCode(wAttr(child, "instr") ?? ""),
          nodes: [child],
        });
      } else if (name !== null && INLINE_CONTAINERS.has(name)) {
        walk(child);
      }
    }
  };
  walk(paragraph);
  // A field the paragraph leaves open is not a field this reads.
  if (open.field !== null) {
    tokens.push({ kind: "other", nodes: open.field.nodes });
  }
  return tokens;
};

const PAGE = "\u0001";
const TOTAL = "\u0002";
const LABEL = String.raw`\p{L}[\p{L}.]{0,11}`;
/** A page number's phrase: an optional word, the number in optional dashes
 *  or brackets, an optional total, an optional word after. */
const PHRASE = new RegExp(
  String.raw`^\s*(?:${LABEL}\s*)?[-–—(\[]?\s*${PAGE}\s*[-–—)\]]?\s*(?:(?:\p{L}{1,4}\.?|[/|])\s*(?:${TOTAL}|\d{1,4})\s*)?(?:\.?\s*${LABEL})?\s*$`,
  "u",
);

const patternOf = (tokens: readonly Token[]): string =>
  tokens
    .map((token) => {
      if (token.kind === "text") {
        return token.text;
      }
      if (token.kind === "field") {
        if (token.code === "PAGE") {
          return PAGE;
        }
        return token.code === "NUMPAGES" || token.code === "SECTIONPAGES"
          ? TOTAL
          : "\u0003";
      }
      return "\u0003";
    })
    .join("");

/** The nodes of a paragraph its page number leaves out, or null for a
 *  paragraph with no page number. `empty` tells a paragraph left with
 *  nothing to show. */
const pageNumberNodes = (
  paragraph: XmlElement,
): { nodes: Set<XmlElement>; empty: boolean } | null => {
  const tokens = tokensOf(paragraph);
  const isPage = (token: Token): boolean =>
    token.kind === "field" && token.code === "PAGE";
  if (!tokens.some(isPage)) {
    return null;
  }
  const removed = new Set<Token>();
  let segment: Token[] = [];
  const close = (): void => {
    if (segment.some(isPage)) {
      const whole = PHRASE.test(patternOf(segment));
      for (const token of segment) {
        if (whole || isPage(token)) {
          removed.add(token);
        }
      }
    }
    segment = [];
  };
  for (const token of tokens) {
    if (token.kind === "break") {
      close();
    } else {
      segment.push(token);
    }
  }
  close();
  const left = tokens.filter((token) => !removed.has(token));
  const empty = left.every(
    (token) =>
      token.kind === "break" ||
      (token.kind === "text" && token.text.trim() === ""),
  );
  const nodes = new Set(
    (empty ? tokens : [...removed]).flatMap((token) => token.nodes),
  );
  return { nodes, empty };
};

/** An element without the given nodes; a run left with no content goes. */
const without = (
  element: XmlElement,
  nodes: ReadonlySet<XmlElement>,
): XmlElement => {
  const elements: XmlElement[] = [];
  for (const child of element.elements ?? []) {
    if (nodes.has(child)) {
      continue;
    }
    if (child.type !== "element") {
      elements.push(child);
      continue;
    }
    const kept = without(child, nodes);
    const run = wName(child) === "r";
    if (
      run &&
      (child.elements ?? []).some((node) => nodes.has(node)) &&
      !(kept.elements ?? []).some(
        (node) => node.type === "element" && wName(node) !== "rPr",
      )
    ) {
      continue;
    }
    elements.push(kept);
  }
  return cloneElement(element, { elements });
};

type Stripped = { block: XmlElement | null; removed: number };

const stripBlock = (block: XmlElement, droppable: boolean): Stripped => {
  const name = wName(block);
  if (name === "p") {
    const found = pageNumberNodes(block);
    if (found === null) {
      return { block, removed: 0 };
    }
    return {
      block: found.empty && droppable ? null : without(block, found.nodes),
      removed: 1,
    };
  }
  const wrapper = name !== null && WRAPPERS.has(name);
  if (!wrapper && (name === null || !TABLE_PARTS.has(name))) {
    return { block, removed: 0 };
  }
  let removed = 0;
  const elements: XmlElement[] = [];
  for (const child of block.elements ?? []) {
    if (child.type !== "element") {
      elements.push(child);
      continue;
    }
    // A cell keeps its paragraphs; a control or custom markup that holds
    // nothing more goes where its paragraphs could.
    const stripped = stripBlock(
      child,
      wrapper && droppable && wName(child) !== "sdtPr",
    );
    removed += stripped.removed;
    if (stripped.block !== null) {
      elements.push(stripped.block);
    }
  }
  if (removed === 0) {
    return { block, removed: 0 };
  }
  const holds = (element: XmlElement): boolean =>
    (wName(element) === "sdt"
      ? (element.elements ?? []).filter(
          (child) => wName(child) === "sdtContent",
        )
      : [element]
    ).some((container) =>
      (container.elements ?? []).some(
        (child) => child.type === "element" && wName(child) !== "sdtEndPr",
      ),
    );
  const rebuilt = cloneElement(block, { elements });
  return {
    block: wrapper && droppable && !holds(rebuilt) ? null : rebuilt,
    removed,
  };
};

/**
 * The blocks of a header or footer without their page numbers, and how
 * many paragraphs lost one.
 */
export const withoutPageNumbers = (
  blocks: readonly XmlElement[],
): { blocks: XmlElement[]; removed: number } => {
  let removed = 0;
  const kept: XmlElement[] = [];
  for (const block of blocks) {
    const stripped = stripBlock(block, true);
    removed += stripped.removed;
    if (stripped.block !== null) {
      kept.push(stripped.block);
    }
  }
  return { blocks: kept, removed };
};
