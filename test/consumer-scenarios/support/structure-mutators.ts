/**
 * editor-shaped tracked changes injected into an existing document, for the
 * structure oracle (`structure-signature.ts`).
 *
 * A mutation edits the story XML in place and writes three documents from
 * one edit list: the marked-up one, and the two endpoints a reviewer reaches
 * by accepting or rejecting every injected change. The endpoints are written
 * here by construction (a deleted row is spliced out of the accepted one, an
 * inserted row out of the rejected one), never read back through folio, so
 * a resolver under test cannot certify itself.
 *
 * The features are drawn independently of one another:
 *
 * - tables: rows deleted and inserted, row-only marks (`w:trPr` alone) or
 *   combined ones (runs and paragraph marks too), recorded paragraph and run
 *   formatting in kept cells, a bookmark spanning cells, a footnote
 *   reference in a kept cell or in a deleted row, nested tables, merged
 *   cells, inserted rows wrapped in a row-level content control or custom
 *   XML element, a table whose every row goes;
 * - body: a tracked paragraph that holds a field, a content control or a
 *   hyperlink, a deleted paragraph that carries a bookmark edge, a section
 *   break on a kept paragraph, a text box in a kept paragraph.
 *
 * Imports nothing from folio: it runs on raw XML.
 */

import type { Random } from "./random.ts";
import {
  isW,
  parseXml,
  wAttr,
  wKid,
  type XmlNode,
} from "./structure-signature.ts";

export type StoryXml = { document: string; footnotes?: string | null };

export type MutatedStories = {
  markup: StoryXml;
  accepted: StoryXml;
  rejected: StoryXml;
  /** How many of each feature the mutation drew; empty when nothing applied. */
  features: Record<string, number>;
};

type Edit = {
  start: number;
  end: number;
  markup: string;
  accepted: string;
  rejected: string;
};

const same = (start: number, end: number, text: string): Edit => ({
  start,
  end,
  markup: text,
  accepted: text,
  rejected: text,
});

const applyEdits = (
  source: string,
  edits: readonly Edit[],
  variant: "markup" | "accepted" | "rejected",
): string => {
  const ordered = [...edits].sort(
    (left, right) => right.start - left.start || right.end - left.end,
  );
  let out = source;
  let limit = Number.POSITIVE_INFINITY;
  for (const edit of ordered) {
    if (edit.end > limit)
      throw new Error("structure mutator: overlapping edits");
    out = out.slice(0, edit.start) + edit[variant] + out.slice(edit.end);
    limit = edit.start;
  }
  return out;
};

const REVISION_DATE = "2026-01-05T10:00:00Z";

class Ids {
  private next: number;
  constructor(source: string) {
    let max = 0;
    for (const match of source.matchAll(/:id="(-?\d+)"/g)) {
      max = Math.max(max, Number.parseInt(match[1] ?? "0", 10));
    }
    this.next = Math.max(max, 1_000) + 1_000;
  }
  fresh(): number {
    this.next += 1;
    return this.next;
  }
}

/** Where a start tag ends (one past its `>`), honouring quoted values. */
const openTagEnd = (xml: string, start: number): number => {
  let quote = "";
  for (let index = start + 1; index < xml.length; index += 1) {
    const char = xml[index];
    if (quote !== "") {
      if (char === quote) quote = "";
    } else if (char === '"' || char === "'") quote = char;
    else if (char === ">") return index + 1;
  }
  throw new Error("structure mutator: open tag");
};

const selfClosing = (xml: string, node: XmlNode): boolean =>
  openTagEnd(xml, node.start) === node.end;

/** Where the end tag of a non-empty element starts. */
const closeTagStart = (xml: string, node: XmlNode): number =>
  xml.lastIndexOf("</", node.end - 1);

const walk = (node: XmlNode, visit: (node: XmlNode) => boolean): void => {
  for (const kid of node.kids) {
    if (visit(kid)) walk(kid, visit);
  }
};

const descendants = (
  node: XmlNode,
  predicate: (node: XmlNode) => boolean,
  stopAt: (node: XmlNode) => boolean = () => false,
): XmlNode[] => {
  const out: XmlNode[] = [];
  walk(node, (kid) => {
    if (predicate(kid)) out.push(kid);
    return !stopAt(kid);
  });
  return out;
};

const TRACKED = new Set([
  "ins",
  "del",
  "moveFrom",
  "moveTo",
  "cellIns",
  "cellDel",
  "cellMerge",
  "trPrChange",
  "tcPrChange",
  "tblPrChange",
  "tblGridChange",
  "pPrChange",
  "rPrChange",
  "sectPrChange",
  "numberingChange",
]);
/** Content a row-deletion does not know how to mark the way a desktop editor does. */
const OPAQUE = new Set(["drawing", "pict", "object", "txbxContent"]);

const hasAny = (node: XmlNode, names: ReadonlySet<string>): boolean =>
  descendants(node, (kid) => kid.ns === "w" && names.has(kid.tag)).length > 0;

const isPlain = (node: XmlNode): boolean =>
  !hasAny(node, TRACKED) &&
  !hasAny(node, OPAQUE) &&
  descendants(
    node,
    (kid) =>
      kid.ns === "m" || (kid.ns === "mc" && kid.tag === "AlternateContent"),
  ).length === 0;

type Tables = { table: XmlNode; rows: XmlNode[]; depth: number }[];

/** Every table, nested ones included, with its rows (in wrappers too). */
const tablesOf = (body: XmlNode): Tables => {
  const out: Tables = [];
  const visit = (node: XmlNode, depth: number) => {
    for (const kid of node.kids) {
      if (isW(kid, "tbl")) {
        const rows = descendants(
          kid,
          (child) => isW(child, "tr"),
          (child) => isW(child, "tr") || isW(child, "tbl"),
        );
        out.push({ table: kid, rows, depth });
        for (const row of rows) visit(row, depth + 1);
      } else if (!isW(kid, "tr")) visit(kid, depth);
    }
  };
  visit(body, 0);
  return out;
};

const cellsOf = (row: XmlNode): XmlNode[] =>
  descendants(
    row,
    (kid) => isW(kid, "tc"),
    (kid) => isW(kid, "tc") || isW(kid, "tbl"),
  );

/** Paragraphs of a cell, not those of its nested tables. */
const paragraphsOf = (container: XmlNode): XmlNode[] =>
  descendants(
    container,
    (kid) => isW(kid, "p"),
    (kid) => isW(kid, "p") || isW(kid, "tbl") || isW(kid, "txbxContent"),
  );

const runsOf = (paragraph: XmlNode): XmlNode[] =>
  descendants(
    paragraph,
    (kid) => isW(kid, "r"),
    (kid) => isW(kid, "r"),
  );

type Context = {
  xml: string;
  prefix: string;
  ids: Ids;
  author: string;
  edits: Edit[];
  features: Record<string, number>;
  footnotes: FootnoteSink | null;
};

const count = (context: Context, feature: string): void => {
  context.features[feature] = (context.features[feature] ?? 0) + 1;
};

const revision = (context: Context, local: string, inner = ""): string => {
  const p = context.prefix;
  const attrs = `${p}:id="${context.ids.fresh()}" ${p}:author="${context.author}" ${p}:date="${REVISION_DATE}"`;
  return inner === ""
    ? `<${p}:${local} ${attrs}/>`
    : `<${p}:${local} ${attrs}>${inner}</${p}:${local}>`;
};

const escapeText = (value: string): string =>
  value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");

/** Runs written by hand, in the document's own prefix. */
const plainRun = (context: Context, text: string): string => {
  const p = context.prefix;
  return `<${p}:r><${p}:t xml:space="preserve">${escapeText(text)}</${p}:t></${p}:r>`;
};

// ------------------------------------------------------------ footnotes ----

class FootnoteSink {
  private readonly added: string[] = [];
  private readonly insertAt: number;
  private nextId: number;
  readonly xml: string;
  readonly prefix: string;
  constructor(xml: string, prefix: string) {
    this.xml = xml;
    this.prefix = prefix;
    const root = parseXml(xml).kids.find((kid) => isW(kid, "footnotes"));
    if (root === undefined || selfClosing(xml, root))
      throw new Error("no footnotes part");
    this.insertAt = closeTagStart(xml, root);
    let max = 0;
    for (const note of root.kids) {
      if (isW(note, "footnote"))
        max = Math.max(max, Number.parseInt(wAttr(note, "id") ?? "0", 10));
    }
    this.nextId = max + 1;
  }
  add(text: string): number {
    const id = this.nextId;
    this.nextId += 1;
    const p = this.prefix;
    this.added.push(
      `<${p}:footnote ${p}:id="${id}"><${p}:p><${p}:r><${p}:footnoteRef/></${p}:r><${p}:r><${p}:t xml:space="preserve"> ${escapeText(text)}</${p}:t></${p}:r></${p}:p></${p}:footnote>`,
    );
    return id;
  }
  result(): string {
    return (
      this.xml.slice(0, this.insertAt) +
      this.added.join("") +
      this.xml.slice(this.insertAt)
    );
  }
}

const footnoteRun = (context: Context, id: number): string => {
  const p = context.prefix;
  return `<${p}:r><${p}:rPr><${p}:vertAlign ${p}:val="superscript"/></${p}:rPr><${p}:footnoteReference ${p}:id="${id}"/></${p}:r>`;
};

/** Where content may be appended inside a paragraph: before its end tag. */
const paragraphEnd = (context: Context, paragraph: XmlNode): number | null =>
  selfClosing(context.xml, paragraph)
    ? null
    : closeTagStart(context.xml, paragraph);

/** Where content may be prepended inside a paragraph: after its pPr. */
const paragraphStart = (
  context: Context,
  paragraph: XmlNode,
): number | null => {
  if (selfClosing(context.xml, paragraph)) return null;
  const properties = wKid(paragraph, "pPr");
  return properties === undefined
    ? openTagEnd(context.xml, paragraph.start)
    : properties.end;
};

// ------------------------------------------------------- row deletion ----

/**
 * A row, and all it holds, marked deleted the way a desktop editor writes it: `w:del`
 * in every `w:trPr`, and with combined marks every run wrapped in `w:del`
 * (its text as `w:delText`) and every paragraph mark deleted too.
 */
const deletedRowMarkup = (
  context: Context,
  row: XmlNode,
  combined: boolean,
  additions: readonly Addition[],
): string => {
  const { xml, prefix: p } = context;
  const local: Edit[] = additions.map(({ at, markup }) => same(at, at, markup));
  const rows = [row, ...descendants(row, (kid) => isW(kid, "tr"))];
  for (const each of rows) {
    const properties = wKid(each, "trPr");
    const mark = revision(context, "del");
    if (properties === undefined) {
      const exceptions = wKid(each, "tblPrEx");
      const at = exceptions?.end ?? openTagEnd(xml, each.start);
      local.push(same(at, at, `<${p}:trPr>${mark}</${p}:trPr>`));
    } else if (selfClosing(xml, properties)) {
      local.push(
        same(
          properties.start,
          properties.end,
          `<${p}:trPr>${mark}</${p}:trPr>`,
        ),
      );
    } else {
      const at = closeTagStart(xml, properties);
      local.push(same(at, at, mark));
    }
  }
  if (combined) {
    for (const paragraph of descendants(row, (kid) => isW(kid, "p"))) {
      local.push(...paragraphMarkEdits(context, paragraph, "del"));
      for (const run of runsOf(paragraph)) {
        const slice = xml
          .slice(run.start, run.end)
          .replaceAll(new RegExp(`<${p}:t(?=[\\s/>])`, "g"), `<${p}:delText`)
          .replaceAll(`</${p}:t>`, `</${p}:delText>`)
          .replaceAll(
            new RegExp(`<${p}:instrText(?=[\\s/>])`, "g"),
            `<${p}:delInstrText`,
          )
          .replaceAll(`</${p}:instrText>`, `</${p}:delInstrText>`);
        local.push(same(run.start, run.end, revision(context, "del", slice)));
      }
    }
  }
  const shifted = local.map((edit) =>
    Object.assign(edit, {
      start: edit.start - row.start,
      end: edit.end - row.start,
    }),
  );
  const rowXml = xml.slice(row.start, row.end);
  return applyEdits(rowXml, shifted, "markup");
};

/** Content spliced into a row before it is marked deleted. */
type Addition = { at: number; markup: string; plain: string };

/** `w:ins`/`w:del` on a paragraph's mark (`w:pPr/w:rPr`), in schema order. */
const paragraphMarkEdits = (
  context: Context,
  paragraph: XmlNode,
  kind: "ins" | "del",
): Edit[] => {
  const { xml, prefix: p } = context;
  if (selfClosing(xml, paragraph)) {
    const open = xml.slice(paragraph.start, paragraph.end - 2);
    return [
      same(
        paragraph.start,
        paragraph.end,
        `${open}><${p}:pPr><${p}:rPr>${revision(context, kind)}</${p}:rPr></${p}:pPr></${p}:p>`,
      ),
    ];
  }
  const properties = wKid(paragraph, "pPr");
  const mark = revision(context, kind);
  if (properties === undefined) {
    const at = openTagEnd(xml, paragraph.start);
    return [same(at, at, `<${p}:pPr><${p}:rPr>${mark}</${p}:rPr></${p}:pPr>`)];
  }
  if (selfClosing(xml, properties))
    return [
      same(
        properties.start,
        properties.end,
        `<${p}:pPr><${p}:rPr>${mark}</${p}:rPr></${p}:pPr>`,
      ),
    ];
  const runProperties = wKid(properties, "rPr");
  if (runProperties !== undefined) {
    if (selfClosing(xml, runProperties))
      return [
        same(
          runProperties.start,
          runProperties.end,
          `<${p}:rPr>${mark}</${p}:rPr>`,
        ),
      ];
    const at = openTagEnd(xml, runProperties.start);
    return [same(at, at, mark)];
  }
  const after = properties.kids.find(
    (kid) => isW(kid, "sectPr") || isW(kid, "pPrChange"),
  );
  const at = after?.start ?? closeTagStart(xml, properties);
  return [same(at, at, `<${p}:rPr>${mark}</${p}:rPr>`)];
};

// ------------------------------------------------------ row insertion ----

const STRIP_FROM_PROPERTIES = new Set([
  "ins",
  "del",
  "trPrChange",
  "cellIns",
  "cellDel",
  "cellMerge",
  "tcPrChange",
]);

const propertiesWithout = (
  context: Context,
  properties: XmlNode | undefined,
  local: string,
): string => {
  const p = context.prefix;
  if (properties === undefined) return "";
  const kept = properties.kids
    .filter((kid) => !(kid.ns === "w" && STRIP_FROM_PROPERTIES.has(kid.tag)))
    .map((kid) => context.xml.slice(kid.start, kid.end))
    .join("");
  return `<${p}:${local}>${kept}</${p}:${local}>`;
};

/**
 * A new row with the grid of `model` (its spans and merges), one paragraph
 * of synthetic text per cell; marked inserted, and plain for the accepted
 * endpoint.
 */
const insertedRow = (
  context: Context,
  model: XmlNode,
  label: string,
  combined: boolean,
): { markup: string; accepted: string } => {
  const p = context.prefix;
  const build = (marked: boolean): string => {
    const rowProperties = propertiesWithout(
      context,
      wKid(model, "trPr"),
      "trPr",
    );
    const mark = marked ? revision(context, "ins") : "";
    let trPr = rowProperties.replace(`</${p}:trPr>`, `${mark}</${p}:trPr>`);
    if (rowProperties === "")
      trPr = marked ? `<${p}:trPr>${mark}</${p}:trPr>` : "";
    const cells = cellsOf(model).map((cell, index) => {
      const tcPr = propertiesWithout(context, wKid(cell, "tcPr"), "tcPr");
      const text = plainRun(context, `${label} c${index}`);
      const content =
        marked && combined ? revision(context, "ins", text) : text;
      const pPr =
        marked && combined
          ? `<${p}:pPr><${p}:rPr>${revision(context, "ins")}</${p}:rPr></${p}:pPr>`
          : "";
      return `<${p}:tc>${tcPr}<${p}:p>${pPr}${content}</${p}:p></${p}:tc>`;
    });
    return `<${p}:tr>${trPr}${cells.join("")}</${p}:tr>`;
  };
  return { markup: build(true), accepted: build(false) };
};

const wrapRow = (context: Context, row: string, wrapper: string): string => {
  const p = context.prefix;
  if (wrapper === "sdt")
    return `<${p}:sdt><${p}:sdtPr><${p}:tag ${p}:val="row"/></${p}:sdtPr><${p}:sdtContent>${row}</${p}:sdtContent></${p}:sdt>`;
  return `<${p}:customXml ${p}:element="row">${row}</${p}:customXml>`;
};

// ------------------------------------------------ in-cell formatting ----

const reformatParagraph = (context: Context, paragraph: XmlNode): Edit[] => {
  const { xml, prefix: p } = context;
  const change = revision(context, "pPrChange", `<${p}:pPr/>`);
  const properties = wKid(paragraph, "pPr");
  if (selfClosing(xml, paragraph)) return [];
  if (properties === undefined) {
    const at = openTagEnd(xml, paragraph.start);
    return [same(at, at, `<${p}:pPr>${change}</${p}:pPr>`)];
  }
  if (selfClosing(xml, properties))
    return [
      same(properties.start, properties.end, `<${p}:pPr>${change}</${p}:pPr>`),
    ];
  const at = closeTagStart(xml, properties);
  return [same(at, at, change)];
};

const reformatRun = (context: Context, run: XmlNode): Edit[] => {
  const { xml, prefix: p } = context;
  if (selfClosing(xml, run)) return [];
  const properties = wKid(run, "rPr");
  if (properties === undefined) {
    const at = openTagEnd(xml, run.start);
    return [
      same(
        at,
        at,
        `<${p}:rPr><${p}:b/>${revision(context, "rPrChange", `<${p}:rPr/>`)}</${p}:rPr>`,
      ),
    ];
  }
  if (selfClosing(xml, properties))
    return [
      same(
        properties.start,
        properties.end,
        `<${p}:rPr><${p}:b/>${revision(context, "rPrChange", `<${p}:rPr/>`)}</${p}:rPr>`,
      ),
    ];
  const old = xml.slice(
    openTagEnd(xml, properties.start),
    closeTagStart(xml, properties),
  );
  const at = closeTagStart(xml, properties);
  return [
    same(at, at, revision(context, "rPrChange", `<${p}:rPr>${old}</${p}:rPr>`)),
  ];
};

// ------------------------------------------------------------ tables ----

export type TableFeatures = {
  /** Chance a table is marked up at all. */
  table: number;
  deleteRow: number;
  insertRow: number;
  combinedMarks: number;
  reformat: number;
  crossCellBookmark: number;
  noteInCell: number;
  noteInRemovedRow: number;
  rowWrapper: number;
  allRowsRemoved: number;
};

export const DEFAULT_TABLE_FEATURES: TableFeatures = {
  table: 0.7,
  deleteRow: 0.25,
  insertRow: 0.2,
  combinedMarks: 0.75,
  reformat: 0.15,
  crossCellBookmark: 0.4,
  noteInCell: 0.3,
  noteInRemovedRow: 0.2,
  rowWrapper: 0.15,
  allRowsRemoved: 0.08,
};

const markUpTable = (
  context: Context,
  random: Random,
  table: XmlNode,
  rows: readonly XmlNode[],
  depth: number,
  features: TableFeatures,
): void => {
  const { prefix: p } = context;
  const plain = rows.filter((row) => isPlain(row));
  if (plain.length === 0) return;
  if (depth > 0) count(context, "nestedTable");
  const removeAll =
    plain.length === rows.length && random.chance(features.allRowsRemoved);
  const deleted = new Set<XmlNode>();
  for (const row of plain) {
    if (removeAll || random.chance(features.deleteRow)) deleted.add(row);
  }
  const kept = rows.filter((row) => !deleted.has(row));
  const combined = random.chance(features.combinedMarks);
  count(context, combined ? "combinedMarks" : "rowOnlyMarks");

  const rowEdits: Edit[] = [];
  for (const row of deleted) {
    const additions: Addition[] = [];
    const paragraph = cellsOf(row).flatMap(paragraphsOf).at(0);
    const at =
      paragraph === undefined ? null : paragraphEnd(context, paragraph);
    if (
      at !== null &&
      context.footnotes !== null &&
      random.chance(features.noteInRemovedRow)
    ) {
      const noteRun = footnoteRun(
        context,
        context.footnotes.add("A note in a deleted row."),
      );
      additions.push({
        at,
        markup: combined ? revision(context, "del", noteRun) : noteRun,
        plain: noteRun,
      });
      count(context, "noteInRemovedRow");
    }
    if (
      descendants(row, (kid) => isW(kid, "vMerge") || isW(kid, "gridSpan"))
        .length > 0
    )
      count(context, "mergedRowRemoved");
    if (descendants(row, (kid) => isW(kid, "tbl")).length > 0)
      count(context, "nestedRowRemoved");
    const original = applyEdits(
      context.xml.slice(row.start, row.end),
      additions.map(({ at: position, plain: text }) =>
        same(position - row.start, position - row.start, text),
      ),
      "markup",
    );
    rowEdits.push({
      start: row.start,
      end: row.end,
      markup: deletedRowMarkup(context, row, combined, additions),
      accepted: "",
      rejected: original,
    });
    count(context, "deleteRow");
  }
  if (kept.length === 0) {
    // A table keeps at least one row: accepted, the table itself goes.
    const local = rowEdits.map((edit) => ({
      ...edit,
      start: edit.start - table.start,
      end: edit.end - table.start,
    }));
    const slice = context.xml.slice(table.start, table.end);
    context.edits.push({
      start: table.start,
      end: table.end,
      markup: applyEdits(slice, local, "markup"),
      accepted: "",
      rejected: applyEdits(slice, local, "rejected"),
    });
    count(context, "allRowsRemoved");
    return;
  }
  context.edits.push(...rowEdits);

  for (const [index, row] of rows.entries()) {
    if (deleted.has(row) || !isPlain(row)) continue;
    if (!random.chance(features.insertRow)) continue;
    const label = `Inserted r${index}.${context.ids.fresh()}`;
    let { markup, accepted } = insertedRow(context, row, label, combined);
    if (random.chance(features.rowWrapper)) {
      const wrapper = random.pick(["sdt", "customXml"]);
      markup = wrapRow(context, markup, wrapper);
      accepted = wrapRow(context, accepted, wrapper);
      count(context, `rowWrapper:${wrapper}`);
    }
    context.edits.push({
      start: row.end,
      end: row.end,
      markup,
      accepted,
      rejected: "",
    });
    count(context, "insertRow");
  }

  const keptParagraphs = kept
    .flatMap((row) => cellsOf(row).filter((cell) => isPlain(cell)))
    .flatMap(paragraphsOf)
    .filter((paragraph) => !selfClosing(context.xml, paragraph));
  for (const paragraph of keptParagraphs) {
    if (!random.chance(features.reformat)) continue;
    const runs = runsOf(paragraph);
    if (runs.length === 0 || random.chance(0.5)) {
      context.edits.push(...reformatParagraph(context, paragraph));
      count(context, "pPrChange");
    } else {
      context.edits.push(...reformatRun(context, random.pick(runs)));
      count(context, "rPrChange");
    }
  }
  if (keptParagraphs.length >= 2 && random.chance(features.crossCellBookmark)) {
    const first = random.int(keptParagraphs.length - 1);
    const last = first + 1 + random.int(keptParagraphs.length - first - 1);
    const from = keptParagraphs[first];
    const to = keptParagraphs[last];
    const startAt = from === undefined ? null : paragraphStart(context, from);
    const endAt = to === undefined ? null : paragraphEnd(context, to);
    if (startAt !== null && endAt !== null) {
      const id = context.ids.fresh();
      context.edits.push(
        same(
          startAt,
          startAt,
          `<${p}:bookmarkStart ${p}:id="${id}" ${p}:name="_StructRef${id}"/>`,
        ),
        same(endAt, endAt, `<${p}:bookmarkEnd ${p}:id="${id}"/>`),
      );
      count(context, "crossCellBookmark");
    }
  }
  if (
    context.footnotes !== null &&
    keptParagraphs.length > 0 &&
    random.chance(features.noteInCell)
  ) {
    const at = paragraphEnd(context, random.pick(keptParagraphs));
    if (at !== null) {
      const id = context.footnotes.add("A note in a cell.");
      context.edits.push(same(at, at, footnoteRun(context, id)));
      count(context, "noteInCell");
    }
  }
};

// -------------------------------------------------------------- body ----

export type BodyFeatures = {
  insertParagraph: number;
  deleteParagraph: number;
  sectionBreak: number;
  textBox: number;
};

export const DEFAULT_BODY_FEATURES: BodyFeatures = {
  insertParagraph: 0.08,
  deleteParagraph: 0.06,
  sectionBreak: 0.04,
  textBox: 0.04,
};

/** A new paragraph holding one structural feature, marked inserted. */
const insertedParagraph = (
  context: Context,
  random: Random,
  label: string,
): { markup: string; accepted: string; feature: string } => {
  const p = context.prefix;
  const feature = random.pick(["field", "sdt", "hyperlink"]);
  const text = (value: string) => plainRun(context, value);
  let inner: string;
  if (feature === "field")
    inner =
      `<${p}:r><${p}:fldChar ${p}:fldCharType="begin"/></${p}:r>` +
      `<${p}:r><${p}:instrText xml:space="preserve"> DATE \\@ "yyyy" </${p}:instrText></${p}:r>` +
      `<${p}:r><${p}:fldChar ${p}:fldCharType="separate"/></${p}:r>${text("2026")}` +
      `<${p}:r><${p}:fldChar ${p}:fldCharType="end"/></${p}:r>`;
  else if (feature === "sdt")
    inner = `<${p}:sdt><${p}:sdtPr><${p}:tag ${p}:val="inline"/></${p}:sdtPr><${p}:sdtContent>${text(label)}</${p}:sdtContent></${p}:sdt>`;
  else
    inner = `<${p}:hyperlink ${p}:anchor="_Top">${text(label)}</${p}:hyperlink>`;
  const head = text(`${label} `);
  return {
    markup: `<${p}:p><${p}:pPr><${p}:rPr>${revision(context, "ins")}</${p}:rPr></${p}:pPr>${revision(context, "ins", head + inner)}</${p}:p>`,
    accepted: `<${p}:p>${head}${inner}</${p}:p>`,
    feature,
  };
};

const markUpBody = (
  context: Context,
  random: Random,
  body: XmlNode,
  features: BodyFeatures,
): void => {
  const { xml, prefix: p } = context;
  const finalSection = wKid(body, "sectPr");
  const paragraphs = body.kids.filter(
    (kid) => isW(kid, "p") && !selfClosing(xml, kid),
  );
  /** A paragraph that holds the end of a bookmark begun before it stays. */
  const reserved = new Set<XmlNode>();
  // The last paragraph stays as it is: it carries the final section.
  for (const [index, paragraph] of paragraphs.slice(0, -1).entries()) {
    const plain = isPlain(paragraph) && !reserved.has(paragraph);
    const sectioned = wKid(wKid(paragraph, "pPr"), "sectPr") !== undefined;
    if (plain && !sectioned && random.chance(features.deleteParagraph)) {
      // Deleted with its mark; a bookmark begun in it outlives it.
      const local: Edit[] = paragraphMarkEdits(context, paragraph, "del");
      for (const run of runsOf(paragraph)) {
        const slice = xml
          .slice(run.start, run.end)
          .replaceAll(new RegExp(`<${p}:t(?=[\\s/>])`, "g"), `<${p}:delText`)
          .replaceAll(`</${p}:t>`, `</${p}:delText>`);
        local.push(same(run.start, run.end, revision(context, "del", slice)));
      }
      const next = paragraphs[index + 1];
      const nextEnd = next === undefined ? null : paragraphEnd(context, next);
      const start = paragraphStart(context, paragraph);
      let bookmark = "";
      if (start !== null && nextEnd !== null && random.chance(0.5)) {
        const id = context.ids.fresh();
        bookmark = `<${p}:bookmarkStart ${p}:id="${id}" ${p}:name="_StructDel${id}"/>`;
        local.push(same(start, start, bookmark));
        context.edits.push(
          same(nextEnd, nextEnd, `<${p}:bookmarkEnd ${p}:id="${id}"/>`),
        );
        if (next !== undefined) reserved.add(next);
        count(context, "bookmarkFromDeleted");
      }
      const shift = (edits: readonly Edit[]) =>
        edits.map((edit) => ({
          ...edit,
          start: edit.start - paragraph.start,
          end: edit.end - paragraph.start,
        }));
      const slice = xml.slice(paragraph.start, paragraph.end);
      const startOnly = local.filter((edit) => edit.markup === bookmark);
      context.edits.push({
        start: paragraph.start,
        end: paragraph.end,
        markup: applyEdits(slice, shift(local), "markup"),
        // Accepted, the bookmark starts where the paragraph was.
        accepted: bookmark,
        rejected:
          bookmark === ""
            ? slice
            : applyEdits(slice, shift(startOnly), "markup"),
      });
      count(context, "deleteParagraph");
      continue;
    }
    if (random.chance(features.insertParagraph)) {
      const shaped = insertedParagraph(
        context,
        random,
        `Inserted p${index}.${context.ids.fresh()}`,
      );
      context.edits.push({
        start: paragraph.end,
        end: paragraph.end,
        markup: shaped.markup,
        accepted: shaped.accepted,
        rejected: "",
      });
      count(context, `insertParagraph:${shaped.feature}`);
      continue;
    }
    if (
      plain &&
      !sectioned &&
      finalSection !== undefined &&
      random.chance(features.sectionBreak)
    ) {
      const section = xml
        .slice(finalSection.start, finalSection.end)
        .replaceAll(/ \w+:rsid\w*="[^"]*"/g, "");
      const properties = wKid(paragraph, "pPr");
      if (properties === undefined) {
        const at = openTagEnd(xml, paragraph.start);
        context.edits.push(same(at, at, `<${p}:pPr>${section}</${p}:pPr>`));
      } else if (selfClosing(xml, properties)) {
        context.edits.push(
          same(
            properties.start,
            properties.end,
            `<${p}:pPr>${section}</${p}:pPr>`,
          ),
        );
      } else {
        const at = closeTagStart(xml, properties);
        context.edits.push(same(at, at, section));
      }
      count(context, "sectionBreak");
      continue;
    }
    if (plain && random.chance(features.textBox)) {
      const at = paragraphEnd(context, paragraph);
      if (at === null) continue;
      const box =
        `<${p}:r><${p}:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:120pt;height:40pt">` +
        `<v:textbox><${p}:txbxContent><${p}:p>${plainRun(context, `Boxed ${context.ids.fresh()}`)}</${p}:p></${p}:txbxContent></v:textbox></v:shape></${p}:pict></${p}:r>`;
      context.edits.push(same(at, at, box));
      count(context, "textBox");
    }
  }
};

// ------------------------------------------------------------ entry ----

export type MutationOptions = {
  tables?: Partial<TableFeatures>;
  body?: Partial<BodyFeatures> | false;
  author?: string;
};

/**
 * Injects editor-shaped tracked changes into `stories`. Content that already
 * carries tracked changes, drawings or math is left as it is.
 */
export const mutateStories = (
  stories: StoryXml,
  random: Random,
  options: MutationOptions = {},
): MutatedStories => {
  const xml = stories.document;
  const root = parseXml(xml);
  const document = root.kids.find((kid) => isW(kid, "document"));
  const body = wKid(document, "body");
  if (document === undefined || body === undefined)
    throw new Error("structure mutator: no document body");
  let footnotes: FootnoteSink | null = null;
  if (typeof stories.footnotes === "string") {
    try {
      footnotes = new FootnoteSink(stories.footnotes, document.prefix || "w");
    } catch {
      footnotes = null;
    }
  }
  const context: Context = {
    xml,
    prefix: document.prefix || "w",
    ids: new Ids(xml + (stories.footnotes ?? "")),
    author: options.author ?? "Structure Mutator",
    edits: [],
    features: {},
    footnotes,
  };
  const tableFeatures = { ...DEFAULT_TABLE_FEATURES, ...options.tables };
  for (const { table, rows, depth } of tablesOf(body)) {
    if (!random.chance(tableFeatures.table)) continue;
    markUpTable(context, random, table, rows, depth, tableFeatures);
  }
  if (options.body !== false)
    markUpBody(context, random, body, {
      ...DEFAULT_BODY_FEATURES,
      ...options.body,
    });
  const edits = dropNested(context.edits);
  const notes = footnotes?.result() ?? stories.footnotes ?? null;
  const variant = (name: "markup" | "accepted" | "rejected"): StoryXml => ({
    document: applyEdits(xml, edits, name),
    footnotes: notes,
  });
  return {
    markup: variant("markup"),
    accepted: variant("accepted"),
    rejected: variant("rejected"),
    features: context.features,
  };
};

/**
 * Edits inside a range another edit replaces are dropped: the outer edit
 * wrote that range in full (a nested table inside a deleted row).
 */
const dropNested = (edits: readonly Edit[]): Edit[] => {
  const replacing = edits.filter((edit) => edit.end > edit.start);
  const inside = (edit: Edit, outer: Edit): boolean =>
    edit.start === edit.end
      ? outer.start < edit.start && edit.start < outer.end
      : outer.start <= edit.start &&
        edit.end <= outer.end &&
        (outer.start < edit.start || edit.end < outer.end);
  return edits.filter(
    (edit) => !replacing.some((outer) => outer !== edit && inside(edit, outer)),
  );
};
