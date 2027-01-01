/**
 * The structure of a document read straight from its story XML, with no
 * part of folio's parser, model or resolver: tables (nesting, rows, the cell
 * grid), where each piece of text sits (body, which table, row and cell, a
 * text box), section breaks, fields, content controls, hyperlinks, drawings,
 * note references and range anchors (bookmarks, comment ranges).
 *
 * A transform that keeps the text but loses structure (a table flattened
 * into body paragraphs, a field reduced to its cached result, a bookmark
 * moved to another cell) changes this signature while every text check
 * still passes.
 *
 * Tracked changes are read in one view: `accept` (insertions kept,
 * deletions gone) or `reject` (the reverse). The rules are written here
 * from the OOXML vocabulary, independent of every resolver they check:
 *
 * - A run, or anything else, in `w:ins`/`w:moveTo` exists only when
 *   accepted; in `w:del`/`w:moveFrom` only when rejected.
 * - A paragraph whose mark is inserted (rejected) or deleted (accepted)
 *   joins the next one; its section break goes with its mark.
 * - A row whose `w:trPr` holds `w:ins` goes when rejected, one holding
 *   `w:del` goes when accepted; a cell marked `w:cellIns`/`w:cellDel` the
 *   same. A table left without rows goes.
 * - Rejected, a recorded `w:tcPrChange`/`w:trPrChange` restores the span,
 *   merge and grid offset it recorded; `w:cellMerge` restores its
 *   original vertical merge.
 * - A bookmark or comment range in removed content outlives it: it is
 *   checked for existence, not position.
 *
 * Normal forms (what is NOT structure): the paragraph marks that end a
 * container's flow before a table or at its end, empty paragraphs that are
 * all a content control holds, a hyperlink with nothing in it, a range mark either side
 * of a paragraph mark, merges a grid cannot show (a continuation with
 * nothing to continue, a start that nothing continues), ids of comments
 * and notes (by order of appearance instead), `_GoBack`.
 *
 * Dependency-free: it also runs where only the packed packages exist.
 */

export type StructureView = "accept" | "reject";

export type FlowSegment = { kind: "flow"; text: string };
export type TableSegment = { kind: "table"; rows: RowSignature[] };
export type Segment = FlowSegment | TableSegment;
export type RowSignature = {
  before: number;
  after: number;
  cells: CellSignature[];
};
export type VerticalMerge = "none" | "start" | "continue";
export type CellSignature = {
  span: number;
  merge: VerticalMerge;
  content: Segment[];
};
export type AnchorLocation = {
  /** Container path, e.g. `main`, `main/t1/r3/c0`, `fn2/tb0`. */
  path: string;
  /** Characters of plain text before the mark in its container. */
  offset: number;
  /** In content the view removes: only its survival is checked. */
  removed: boolean;
};
export type AnchorSignature = { start?: AnchorLocation; end?: AnchorLocation };
export type StructureSignature = {
  main: Segment[];
  /** Notes in the order the stories reference them. */
  notes: Segment[][];
  anchors: Map<string, AnchorSignature>;
};

export type StoryParts = {
  document: string;
  footnotes?: string | null;
  endnotes?: string | null;
};

// ---------------------------------------------------------------- XML ----

export type XmlNode = {
  ns: string;
  namespaceUri?: string;
  /** The prefix as written, for splicing new markup next to this element. */
  prefix: string;
  /** The local name. */
  tag: string;
  attrs: Map<string, string>;
  kids: XmlNode[];
  text: string;
  /** Source range of the whole element, end exclusive. */
  start: number;
  end: number;
};

const W_URIS = new Set([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main",
]);
const MC_URI = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const M_URIS = new Set([
  "http://schemas.openxmlformats.org/officeDocument/2006/math",
  "http://purl.oclc.org/ooxml/officeDocument/math",
]);
const W = "w";
const MC = "mc";
const M = "m";

const namespaceKind = (uri: string | undefined): string => {
  if (uri === undefined) return "?";
  if (W_URIS.has(uri)) return W;
  if (uri === MC_URI) return MC;
  if (M_URIS.has(uri)) return M;
  return uri;
};

const ENTITIES: Record<string, string> = {
  lt: "<",
  gt: ">",
  amp: "&",
  quot: '"',
  apos: "'",
};

const decode = (value: string): string =>
  value.includes("&")
    ? value.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-z]+);/g, (whole, code) => {
        if (code.startsWith("#x"))
          return String.fromCodePoint(Number.parseInt(code.slice(2), 16));
        if (code.startsWith("#"))
          return String.fromCodePoint(Number.parseInt(code.slice(1), 10));
        return ENTITIES[code] ?? whole;
      })
    : value;

const ATTRIBUTE = /([^\s=/>]+)\s*=\s*("([^"]*)"|'([^']*)')/g;

/** A minimal namespace-aware XML reader for well-formed package parts. */
export const parseXml = (xml: string, editComparison = false): XmlNode => {
  const root: XmlNode = {
    ns: "",
    prefix: "",
    tag: "#root",
    attrs: new Map(),
    kids: [],
    text: "",
    start: 0,
    end: xml.length,
  };
  const stack: { node: XmlNode; scope: Map<string, string> }[] = [
    { node: root, scope: new Map([["xml", "xml"]]) },
  ];
  let index = 0;
  while (index < xml.length) {
    const open = xml.indexOf("<", index);
    const top = stack.at(-1);
    if (top === undefined) throw new Error("XML: unbalanced");
    if (open === -1) break;
    if (open > index) {
      // XML 1.0 §2.11 treats literal CRLF, CR and LF as one line end.
      // Comparing each as a space in edited text is a display assumption,
      // unproven in Word. Decode references only after folding literal ends.
      const raw = xml.slice(index, open);
      top.node.text += decode(
        editComparison && isW(top.node, "t")
          ? raw.replaceAll(/\r\n?|\n/gu, " ")
          : raw,
      );
    }
    if (xml.startsWith("<!--", open)) {
      index = xml.indexOf("-->", open) + 3;
      if (index < 3) throw new Error("XML: open comment");
      continue;
    }
    if (xml.startsWith("<![CDATA[", open)) {
      const close = xml.indexOf("]]>", open);
      if (close === -1) throw new Error("XML: open CDATA");
      top.node.text += xml.slice(open + 9, close);
      index = close + 3;
      continue;
    }
    if (xml.startsWith("<?", open)) {
      index = xml.indexOf("?>", open) + 2;
      if (index < 2) throw new Error("XML: open declaration");
      continue;
    }
    if (xml.startsWith("<!", open)) throw new Error("XML: DTD not supported");
    let close = open + 1;
    let quote = "";
    for (; close < xml.length; close += 1) {
      const char = xml[close];
      if (quote !== "") {
        if (char === quote) quote = "";
      } else if (char === '"' || char === "'") quote = char;
      else if (char === ">") break;
    }
    if (close >= xml.length) throw new Error("XML: open tag");
    const tag = xml.slice(open + 1, close);
    index = close + 1;
    if (tag.startsWith("/")) {
      const closed = stack.pop();
      if (closed === undefined || stack.length === 0)
        throw new Error("XML: stray end tag");
      closed.node.end = index;
      continue;
    }
    const selfClosing = tag.endsWith("/");
    const body = selfClosing ? tag.slice(0, -1) : tag;
    const nameEnd = body.search(/[\s]/);
    const qname = nameEnd === -1 ? body : body.slice(0, nameEnd);
    const scope = new Map(top.scope);
    const rawAttrs: [string, string][] = [];
    for (const match of body.slice(qname.length).matchAll(ATTRIBUTE)) {
      const name = match[1] ?? "";
      const value = decode(match[3] ?? match[4] ?? "");
      if (name === "xmlns") scope.set("", value);
      else if (name.startsWith("xmlns:")) scope.set(name.slice(6), value);
      else rawAttrs.push([name, value]);
    }
    const colon = qname.indexOf(":");
    const prefix = colon === -1 ? "" : qname.slice(0, colon);
    const node: XmlNode = {
      ns: namespaceKind(scope.get(prefix)),
      namespaceUri: scope.get(prefix) ?? "",
      prefix,
      tag: colon === -1 ? qname : qname.slice(colon + 1),
      attrs: new Map(),
      kids: [],
      text: "",
      start: open,
      end: index,
    };
    for (const [name, value] of rawAttrs) {
      const at = name.indexOf(":");
      const key =
        at === -1
          ? name
          : `${namespaceKind(scope.get(name.slice(0, at)))}:${name.slice(at + 1)}`;
      node.attrs.set(key, value);
    }
    top.node.kids.push(node);
    if (!selfClosing) stack.push({ node, scope });
  }
  if (stack.length !== 1) throw new Error("XML: unclosed element");
  return root;
};

export const isW = (node: XmlNode, local: string): boolean =>
  node.ns === W && node.tag === local;
export const wKid = (
  node: XmlNode | undefined,
  local: string,
): XmlNode | undefined => node?.kids.find((kid) => isW(kid, local));
export const wAttr = (
  node: XmlNode | undefined,
  local: string,
): string | undefined => node?.attrs.get(`${W}:${local}`);

/** The branch of a compatibility block a consumer reads: the first choice. */
const chosenBranch = (node: XmlNode): XmlNode | undefined =>
  node.kids.find((kid) => kid.ns === MC && kid.tag === "Choice") ??
  node.kids.find((kid) => kid.ns === MC && kid.tag === "Fallback");

// ------------------------------------------------------------ reading ----

const INSERTED = new Set(["ins", "moveTo"]);
const DELETED = new Set(["del", "moveFrom"]);
const TRANSPARENT = new Set(["smartTag", "customXml", "dir", "bdo"]);
const RANGE_STARTS = new Map([
  ["bookmarkStart", "B"],
  ["commentRangeStart", "CR"],
]);
const RANGE_ENDS = new Map([
  ["bookmarkEnd", "B"],
  ["commentRangeEnd", "CR"],
]);
const IGNORED_BOOKMARKS = new Set(["_GoBack"]);
/** Marks the flow text carries; plain text is everything else. */
const MARK_OPEN = "⟦";
const MARK_CLOSE = "⟧";
const PARAGRAPH = "¶";
const SECTION = "§";

type Field = { instr: string; code: boolean };

type Reader = {
  view: StructureView;
  editLinks?: ReadonlyMap<string, string>;
  /** Whether comment ranges and references are read. */
  comments: boolean;
  anchors: Map<string, AnchorSignature>;
  /** Bookmark ids → names within the story being read. */
  bookmarkNames: Map<string, string>;
  /** Comment ids → ordinal of first appearance. */
  commentOrdinals: Map<string, number>;
  /** Note ids referenced, in order, by kind. */
  noteRefs: { kind: "footnote" | "endnote"; id: string }[];
  /** Story prefix for bookmark ids (ids are per part). */
  story: string;
};

/** Builds the segments of one container: a story, a cell, a text box. */
class Container {
  readonly segments: Segment[] = [];
  private text = "";
  private plain = 0;
  private fields: Field[] = [];
  private textBoxes = 0;
  private tables = 0;
  private rangeMarks: { edge: "start" | "end"; key: string }[] = [];
  readonly reader: Reader;
  readonly path: string;

  constructor(reader: Reader, path: string) {
    this.reader = reader;
    this.path = path;
  }

  /** Whether plain text being read now is a field's code, not its result. */
  private get inCode(): boolean {
    return this.fields.at(-1)?.code === true;
  }

  emitText(value: string): void {
    if (value === "" || this.inCode) return;
    const field = this.fields.at(-1);
    if (
      this.reader.editLinks &&
      field &&
      fieldKeyword(field.instr) === "LISTNUM"
    )
      return;
    this.text += value;
    this.plain += value.length;
  }

  emitMark(mark: string): void {
    this.text += `${MARK_OPEN}${mark}${MARK_CLOSE}`;
  }

  paragraphMark(section: boolean): void {
    this.text += PARAGRAPH;
    if (section) this.text += SECTION;
  }

  fieldBegin(): void {
    this.fields.push({ instr: "", code: true });
  }

  fieldInstr(value: string): void {
    const field = this.fields.at(-1);
    if (field?.code === true) field.instr += value;
  }

  fieldSeparate(): void {
    const field = this.fields.at(-1);
    if (field === undefined) return;
    field.code = false;
  }

  fieldEnd(): void {
    const field = this.fields.pop();
    if (field === undefined) return;
    this.emitMark(
      `F:${this.reader.editLinks ? encodeURIComponent(field.instr.trim()) : fieldKeyword(field.instr)}`,
    );
  }

  anchor(kind: "start" | "end", key: string, removed: boolean): void {
    const entry = this.reader.anchors.get(key) ?? {};
    if (entry[kind] !== undefined) return;
    entry[kind] = { path: this.path, offset: this.plain, removed };
    this.reader.anchors.set(key, entry);
  }

  emitRangeMark(edge: "start" | "end", key: string, removed: boolean): void {
    this.anchor(edge, key, removed);
    if (removed) return;
    this.emitMark(`${edge === "start" ? "" : "/"}${key}`);
    this.rangeMarks.push({ edge, key });
  }

  reanchorRangeMark(edge: "start" | "end", key: string): void {
    const entry = this.reader.anchors.get(key) ?? {};
    entry[edge] = { path: this.path, offset: this.plain, removed: false };
    this.reader.anchors.set(key, entry);
    this.emitMark(`${edge === "start" ? "" : "/"}${key}`);
    this.rangeMarks.push({ edge, key });
  }

  takeLeadingRangeMarks(): { edge: "start" | "end"; key: string }[] {
    if (
      this.rangeMarks.length === 0 ||
      !RANGE_MARKS_ONLY.test(normalFlow(this.text))
    )
      return [];
    const carried = this.rangeMarks;
    this.text = "";
    this.rangeMarks = [];
    return carried;
  }

  pushTable(rows: RowSignature[]): void {
    if (rows.length === 0) return;
    this.flush();
    this.segments.push({ kind: "table", rows });
    this.tables += 1;
  }

  tablePath(): string {
    return `${this.path}/t${this.tables}`;
  }

  nextTextBoxPath(): string {
    const path = `${this.path}/tb${this.textBoxes}`;
    this.textBoxes += 1;
    return path;
  }

  private flush(): void {
    const text = normalFlow(this.text);
    this.text = "";
    this.rangeMarks = [];
    if (text === "") return;
    this.segments.push({ kind: "flow", text });
  }

  finish(): Segment[] {
    this.flush();
    return this.segments;
  }
}

/** A flow holding nothing except live range marks (no text, control, or section break). */
const RANGE_MARKS_ONLY = /^(?:⟦(?:B|\/B|CR|\/CR):[^⟧]*⟧)+$/;

const fieldKeyword = (instr: string): string =>
  (instr.trim().split(/\s+/)[0] ?? "").toUpperCase();

/**
 * Normal form of a flow: range marks after the paragraph marks they touch,
 * and no paragraph marks at its end (the container or a table ends it).
 */
const normalFlow = (text: string): string => {
  let current = text;
  for (;;) {
    const next = current.replace(
      /((?:⟦(?:B|\/B|CR|\/CR):[^⟧]*⟧)+)(¶+)/g,
      "$2$1",
    );
    if (next === current) break;
    current = next;
  }
  // A block content control left with nothing but empty paragraphs is
  // empty: a writer may keep one paragraph in it, as the format asks.
  current = current.replaceAll(/⟦S⟧¶+⟦\/S⟧/g, "⟦S⟧⟦/S⟧");
  // A hyperlink with nothing in it shows nothing and links nothing.
  current = current.replaceAll("⟦H⟧⟦/H⟧", "");
  // Rejected splits leave adjacent fragments. Only equal destinations and
  // attributes can coalesce. A removed fragment may leave an empty pair.
  current = current
    .replaceAll(/⟦H:([^⟧]*)⟧⟦\/H:\1⟧/gu, "")
    .replaceAll(/⟦\/H:([^⟧]*)⟧⟦H:\1⟧/gu, "");
  // Drop the trailing paragraph marks, keeping range marks after them.
  const match = /(?:¶|⟦(?:B|\/B|CR|\/CR):[^⟧]*⟧)*$/.exec(current);
  if (match === null || match[0] === "") return current;
  const tail = match[0];
  return current.slice(0, match.index) + tail.replaceAll(PARAGRAPH, "");
};

/** Whether `node` (a paragraph, a row) exists in the view, by its marks. */
const keptIn = (view: StructureView, marks: XmlNode | undefined): boolean => {
  if (marks === undefined) return true;
  for (const kid of marks.kids) {
    if (kid.ns !== W) continue;
    if (view === "accept" && DELETED.has(kid.tag)) return false;
    if (view === "reject" && INSERTED.has(kid.tag)) return false;
  }
  return true;
};

const wrapperKept = (view: StructureView, node: XmlNode): boolean | null => {
  if (node.ns !== W) return null;
  if (INSERTED.has(node.tag)) return view === "accept";
  if (DELETED.has(node.tag)) return view === "reject";
  return null;
};

/** Range marks inside content the view removes still exist. */
const hoistRangeMarks = (container: Container, node: XmlNode): void => {
  for (const kid of node.kids) {
    if (kid.ns === W && (RANGE_STARTS.has(kid.tag) || RANGE_ENDS.has(kid.tag)))
      rangeMark(container, kid, true);
    else hoistRangeMarks(container, kid);
  }
};

const rangeMark = (
  container: Container,
  node: XmlNode,
  removed: boolean,
): void => {
  const reader = container.reader;
  const id = wAttr(node, "id") ?? "";
  const startKind = RANGE_STARTS.get(node.tag);
  const endKind = RANGE_ENDS.get(node.tag);
  const kind = startKind ?? endKind;
  if (kind === undefined) return;
  let key: string;
  if (kind === "B") {
    const storyId = `${reader.story}:${id}`;
    if (startKind !== undefined) {
      const name = wAttr(node, "name") ?? "";
      reader.bookmarkNames.set(storyId, name);
    }
    const name = reader.bookmarkNames.get(storyId);
    if (name === undefined || IGNORED_BOOKMARKS.has(name)) return;
    key = `B:${name}`;
  } else {
    if (!reader.comments) return;
    let ordinal = reader.commentOrdinals.get(id);
    if (ordinal === undefined) {
      ordinal = reader.commentOrdinals.size;
      reader.commentOrdinals.set(id, ordinal);
    }
    key = `CR:${ordinal}`;
  }
  const edge = startKind !== undefined ? "start" : "end";
  container.emitRangeMark(edge, key, removed);
};

const readRunChild = (container: Container, node: XmlNode): void => {
  const reader = container.reader;
  if (node.ns === MC && node.tag === "AlternateContent") {
    const branch = chosenBranch(node);
    if (branch !== undefined)
      for (const kid of branch.kids) readRunChild(container, kid);
    return;
  }
  if (node.ns === M) {
    if (node.tag === "t") container.emitText(node.text);
    else for (const kid of node.kids) readInline(container, kid);
    return;
  }
  if (
    reader.editLinks &&
    node.tag === "sym" &&
    (node.ns === W ||
      node.ns === "http://schemas.microsoft.com/office/word/2015/wordml/symex")
  ) {
    container.emitMark(
      `sym:${JSON.stringify([wAttr(node, "font"), wAttr(node, "char")])}`,
    );
    return;
  }
  if (node.ns !== W) return;
  switch (node.tag) {
    case "t":
    case "delText":
      container.emitText(node.text);
      return;
    case "instrText":
    case "delInstrText":
      container.fieldInstr(node.text);
      return;
    case "fldChar": {
      const type = wAttr(node, "fldCharType");
      if (type === "begin") container.fieldBegin();
      else if (type === "separate") container.fieldSeparate();
      else if (type === "end") container.fieldEnd();
      return;
    }
    case "tab":
    case "ptab":
      container.emitText("\t");
      return;
    case "br":
    case "cr":
      container.emitText(wAttr(node, "type") === "page" ? "\f" : "\n");
      return;
    case "noBreakHyphen":
      container.emitText("‑");
      return;
    case "sym":
      container.emitText("￼");
      return;
    case "footnoteReference":
    case "endnoteReference": {
      const kind = node.tag === "footnoteReference" ? "footnote" : "endnote";
      reader.noteRefs.push({ kind, id: wAttr(node, "id") ?? "" });
      container.emitMark(kind === "footnote" ? "FN" : "EN");
      return;
    }
    case "commentReference": {
      if (!reader.comments) return;
      const id = wAttr(node, "id") ?? "";
      let ordinal = reader.commentOrdinals.get(id);
      if (ordinal === undefined) {
        ordinal = reader.commentOrdinals.size;
        reader.commentOrdinals.set(id, ordinal);
      }
      container.emitMark(`C:${ordinal}`);
      return;
    }
    case "drawing":
    case "pict":
    case "object":
      if (
        reader.editLinks &&
        node.tag === "pict" &&
        node.attrs.size === 0 &&
        node.kids.length === 0 &&
        !node.text.trim()
      )
        return;
      container.emitMark("D");
      readTextBoxes(container, node);
      return;
    default:
      return;
  }
};

/** Text boxes drawn in `node`, each a container of its own at this place. */
const readTextBoxes = (container: Container, node: XmlNode): void => {
  for (const kid of node.kids) {
    if (kid.ns === MC && kid.tag === "AlternateContent") {
      const branch = chosenBranch(kid);
      if (branch !== undefined) readTextBoxes(container, branch);
    } else if (isW(kid, "txbxContent")) {
      const box = new Container(container.reader, container.nextTextBoxPath());
      readBlocks(box, kid);
      container.emitMark(`TB:${serializeSegments(box.finish())}`);
    } else readTextBoxes(container, kid);
  }
};

const readInline = (container: Container, node: XmlNode): void => {
  const view = container.reader.view;
  const kept = wrapperKept(view, node);
  if (kept === false) {
    hoistRangeMarks(container, node);
    return;
  }
  if (kept === true) {
    for (const kid of node.kids) readInline(container, kid);
    return;
  }
  if (node.ns === MC && node.tag === "AlternateContent") {
    const branch = chosenBranch(node);
    if (branch !== undefined)
      for (const kid of branch.kids) readInline(container, kid);
    return;
  }
  if (node.ns === M) {
    readRunChild(container, node);
    return;
  }
  if (node.ns !== W) return;
  if (RANGE_STARTS.has(node.tag) || RANGE_ENDS.has(node.tag)) {
    rangeMark(container, node, false);
    return;
  }
  switch (node.tag) {
    case "r":
      for (const kid of node.kids) readRunChild(container, kid);
      return;
    case "hyperlink": {
      const links = container.reader.editLinks;
      const attrs = [...node.attrs]
        .map(([key, value]) => {
          if (
            links &&
            (key ===
              "http://schemas.openxmlformats.org/officeDocument/2006/relationships:id" ||
              key ===
                "http://purl.oclc.org/ooxml/officeDocument/relationships:id")
          ) {
            return [
              key,
              links.get(
                (container.reader.story === "main"
                  ? "main"
                  : container.reader.story.slice(0, 2)) +
                  ":" +
                  value,
              ) ?? ["unresolved", value],
            ];
          }
          if (key === "w:history") {
            if (value === "true" || value === "on") return [key, "1"];
            if (value === "false" || value === "off") return [key, "0"];
          }
          return [key, value];
        })
        .sort();
      const mark = links
        ? "H:" + encodeURIComponent(JSON.stringify(attrs))
        : "H";
      container.emitMark(mark);
      for (const kid of node.kids) readInline(container, kid);
      container.emitMark("/" + mark);
      return;
    }
    case "fldSimple":
      if (container.reader.editLinks) {
        container.fieldBegin();
        container.fieldInstr(wAttr(node, "instr") ?? "");
        container.fieldSeparate();
        for (const kid of node.kids) readInline(container, kid);
        container.fieldEnd();
        return;
      }
      container.emitMark("FS");
      for (const kid of node.kids) readInline(container, kid);
      container.emitMark(`F:${fieldKeyword(wAttr(node, "instr") ?? "")}`);
      return;
    case "sdt":
      container.emitMark("S");
      for (const kid of wKid(node, "sdtContent")?.kids ?? [])
        readInline(container, kid);
      container.emitMark("/S");
      return;
    default:
      if (TRANSPARENT.has(node.tag))
        for (const kid of node.kids) readInline(container, kid);
  }
};

const readParagraph = (container: Container, node: XmlNode): void => {
  const properties = wKid(node, "pPr");
  for (const kid of node.kids) {
    if (kid !== properties) readInline(container, kid);
  }
  const markKept = keptIn(container.reader.view, wKid(properties, "rPr"));
  if (markKept)
    container.paragraphMark(wKid(properties, "sectPr") !== undefined);
};

/** Block content: paragraphs, tables, block-level controls and marks. */
const readBlocks = (container: Container, parent: XmlNode): void => {
  for (const node of parent.kids) readBlock(container, node);
};

const readBlock = (container: Container, node: XmlNode): void => {
  const view = container.reader.view;
  const kept = wrapperKept(view, node);
  if (kept === false) {
    hoistRangeMarks(container, node);
    return;
  }
  if (kept === true) {
    readBlocks(container, node);
    return;
  }
  if (node.ns === MC && node.tag === "AlternateContent") {
    const branch = chosenBranch(node);
    if (branch !== undefined) readBlocks(container, branch);
    return;
  }
  if (node.ns !== W) return;
  if (RANGE_STARTS.has(node.tag) || RANGE_ENDS.has(node.tag)) {
    rangeMark(container, node, false);
    return;
  }
  switch (node.tag) {
    case "p":
      readParagraph(container, node);
      return;
    case "tbl":
      readTable(container, node);
      return;
    case "sdt":
      container.emitMark("S");
      readBlocks(container, wKid(node, "sdtContent") ?? node);
      container.emitMark("/S");
      return;
    case "altChunk":
      container.emitMark("ALT");
      return;
    default:
      if (TRANSPARENT.has(node.tag)) readBlocks(container, node);
  }
};

type RawCell = {
  span: number;
  merge: VerticalMerge;
  content: Segment[];
};
type RawRow = { before: number; after: number; cells: RawCell[] };

const integer = (value: string | undefined, fallback: number): number => {
  const parsed = value === undefined ? Number.NaN : Number.parseInt(value, 10);
  return Number.isFinite(parsed) ? parsed : fallback;
};

/** `w:cellMerge` states as merges. */
const CELL_MERGE_STATES = new Map<string, VerticalMerge>([
  ["rest", "start"],
  ["cont", "continue"],
]);

const mergeOf = (vMerge: XmlNode | undefined): VerticalMerge => {
  if (vMerge === undefined) return "none";
  return wAttr(vMerge, "val") === "restart" ? "start" : "continue";
};

/** Rows and cells sit in the table directly or in transparent wrappers. */
const collect = (
  parent: XmlNode,
  local: string,
  view: StructureView,
  out: XmlNode[],
  marks: XmlNode[],
): void => {
  for (const kid of parent.kids) {
    if (kid.ns === W && kid.tag === local) out.push(kid);
    else if (kid.ns === W && kid.tag === "sdt")
      collect(wKid(kid, "sdtContent") ?? kid, local, view, out, marks);
    else if (kid.ns === W && TRANSPARENT.has(kid.tag))
      collect(kid, local, view, out, marks);
    else if (wrapperKept(view, kid) === true)
      collect(kid, local, view, out, marks);
    else if (
      kid.ns === W &&
      (RANGE_STARTS.has(kid.tag) || RANGE_ENDS.has(kid.tag))
    )
      marks.push(kid);
  }
};

const readTable = (container: Container, table: XmlNode): void => {
  const reader = container.reader;
  const view = reader.view;
  const path = container.tablePath();
  const rowNodes: XmlNode[] = [];
  const tableMarks: XmlNode[] = [];
  collect(table, "tr", view, rowNodes, tableMarks);
  for (const mark of tableMarks) rangeMark(container, mark, true);
  const rows: RawRow[] = [];
  for (const row of rowNodes) {
    let properties = wKid(row, "trPr");
    if (!keptIn(view, properties)) {
      hoistRangeMarks(container, row);
      continue;
    }
    const recorded = wKid(properties, "trPrChange");
    if (view === "reject" && recorded !== undefined)
      properties = wKid(recorded, "trPr") ?? properties;
    const rowPath = `${path}/r${rows.length}`;
    const cellNodes: XmlNode[] = [];
    const rowMarks: XmlNode[] = [];
    collect(row, "tc", view, cellNodes, rowMarks);
    const cells: RawCell[] = [];
    for (const cell of cellNodes) {
      let cellProperties = wKid(cell, "tcPr");
      const inserted = wKid(cellProperties, "cellIns") !== undefined;
      const deleted = wKid(cellProperties, "cellDel") !== undefined;
      if ((view === "accept" && deleted) || (view === "reject" && inserted)) {
        hoistRangeMarks(container, cell);
        continue;
      }
      const cellMerge = wKid(cellProperties, "cellMerge");
      const recordedCell = wKid(cellProperties, "tcPrChange");
      if (view === "reject" && recordedCell !== undefined)
        cellProperties = wKid(recordedCell, "tcPr") ?? cellProperties;
      let merge = mergeOf(wKid(cellProperties, "vMerge"));
      if (cellMerge !== undefined) {
        const value =
          view === "accept"
            ? wAttr(cellMerge, "vMerge")
            : wAttr(cellMerge, "vMergeOrig");
        merge = CELL_MERGE_STATES.get(value ?? "") ?? "none";
      }
      const box = new Container(reader, `${rowPath}/c${cells.length}`);
      if (rows.length === 0 && cells.length === 0)
        for (const mark of container.takeLeadingRangeMarks())
          box.reanchorRangeMark(mark.edge, mark.key);
      if (cells.length === 0)
        for (const mark of rowMarks) rangeMark(box, mark, true);
      readBlocks(box, cell);
      cells.push({
        span: Math.max(
          1,
          integer(wAttr(wKid(cellProperties, "gridSpan"), "val"), 1),
        ),
        merge,
        content: box.finish(),
      });
    }
    rows.push({
      before: integer(wAttr(wKid(properties, "gridBefore"), "val"), 0),
      after: integer(wAttr(wKid(properties, "gridAfter"), "val"), 0),
      cells,
    });
  }
  container.pushTable(normalMerges(rows));
};

/** Merges as a grid shows them: by column, not as written. */
const normalMerges = (rows: RawRow[]): RowSignature[] => {
  const grids = rows.map((row) => {
    const byColumn = new Map<number, RawCell>();
    let column = row.before;
    for (const cell of row.cells) {
      byColumn.set(column, cell);
      column += cell.span;
    }
    return byColumn;
  });
  return rows.map((row, rowIndex) => {
    let column = row.before;
    const cells = row.cells.map((cell) => {
      const above = grids[rowIndex - 1]?.get(column);
      const below = grids[rowIndex + 1]?.get(column);
      column += cell.span;
      const continues =
        above !== undefined &&
        above.merge !== "none" &&
        above.span === cell.span;
      const continued =
        below !== undefined &&
        below.merge === "continue" &&
        below.span === cell.span;
      let merge: VerticalMerge = "none";
      if (cell.merge === "continue" && continues) merge = "continue";
      else if (cell.merge !== "none" && continued) merge = "start";
      return { ...cell, merge };
    });
    return { before: row.before, after: row.after, cells };
  });
};

const storyBody = (root: XmlNode, local: string): XmlNode | undefined => {
  const top = root.kids.find((kid) => kid.ns === W);
  if (top === undefined) return undefined;
  return local === "document" ? wKid(top, "body") : top;
};

export type StructureOptions = {
  /**
   * Read comment ranges and references (default). A check whose transform
   * adds or removes comments on purpose leaves them out.
   */
  comments?: boolean;
  /** Compare resolved link attributes and field instructions across an edit. */
  editLinks?: ReadonlyMap<string, string>;
};

/** The structure signature of a package's stories in one view. */
export const structureOf = (
  parts: StoryParts,
  view: StructureView,
  options: StructureOptions = {},
): StructureSignature => {
  const reader: Reader = {
    view,
    comments: options.comments ?? true,
    ...(options.editLinks && { editLinks: options.editLinks }),
    anchors: new Map(),
    bookmarkNames: new Map(),
    commentOrdinals: new Map(),
    noteRefs: [],
    story: "main",
  };
  const document = storyBody(
    parseXml(parts.document, !!options.editLinks),
    "document",
  );
  if (document === undefined)
    throw new Error("structure: document part has no body");
  const main = new Container(reader, "main");
  readBlocks(main, document);
  const segments = main.finish();
  const notesOf = (xml: string | null | undefined, local: string) => {
    const byId = new Map<string, XmlNode>();
    if (xml === null || xml === undefined) return byId;
    const top = storyBody(parseXml(xml, !!options.editLinks), local);
    for (const note of top?.kids ?? []) {
      if (isW(note, local)) byId.set(wAttr(note, "id") ?? "", note);
    }
    return byId;
  };
  const footnotes = notesOf(parts.footnotes, "footnotes");
  const endnotes = notesOf(parts.endnotes, "endnotes");
  const notes: Segment[][] = [];
  // Notes may reference notes; read the queue as it grows.
  for (let index = 0; index < reader.noteRefs.length; index += 1) {
    const reference = reader.noteRefs[index];
    if (reference === undefined) break;
    const source =
      reference.kind === "footnote"
        ? footnotes.get(reference.id)
        : endnotes.get(reference.id);
    const prefix = reference.kind === "footnote" ? "fn" : "en";
    reader.story = `${prefix}${reference.id}`;
    const note = new Container(reader, `${prefix}${index}`);
    if (source !== undefined) readBlocks(note, source);
    else note.emitMark("MISSING");
    notes.push(note.finish());
  }
  return { main: segments, notes, anchors: reader.anchors };
};

// ----------------------------------------------------------- compare ----

const MERGE_MARKS: Record<VerticalMerge, string> = {
  none: "",
  start: "^",
  continue: "|",
};

export const serializeSegments = (segments: readonly Segment[]): string =>
  segments
    .map((segment) =>
      segment.kind === "flow"
        ? JSON.stringify(segment.text)
        : `T[${segment.rows
            .map(
              (row) =>
                `${row.before > 0 ? `<${row.before}` : ""}${row.cells
                  .map(
                    (cell) =>
                      `${cell.span > 1 ? `${cell.span}*` : ""}${MERGE_MARKS[cell.merge]}(${serializeSegments(cell.content)})`,
                  )
                  .join(",")}${row.after > 0 ? `>${row.after}` : ""}`,
            )
            .join(";")}]`,
    )
    .join("+");

/** Row counts of every table, nested ones in brackets: `[3,[2],5]`. */
export const tableShape = (segments: readonly Segment[]): string => {
  const parts: string[] = [];
  for (const segment of segments) {
    if (segment.kind !== "table") continue;
    const nested = segment.rows
      .flatMap((row) => row.cells.map((cell) => tableShape(cell.content)))
      .filter((shape) => shape !== "[]");
    parts.push(
      nested.length > 0
        ? `${segment.rows.length}${nested.join("")}`
        : `${segment.rows.length}`,
    );
  }
  return `[${parts.join(",")}]`;
};

export type StructureMismatch = { path: string; message: string };

const snippet = (left: string, right: string): string => {
  let at = 0;
  while (at < left.length && left[at] === right[at]) at += 1;
  const from = Math.max(0, at - 30);
  const show = (value: string) => JSON.stringify(value.slice(from, at + 50));
  return `at ${at}: expected ${show(left)} got ${show(right)}`;
};

const diffSegments = (
  expected: readonly Segment[],
  actual: readonly Segment[],
  path: string,
  out: StructureMismatch[],
): void => {
  if (out.length >= 8) return;
  const kinds = (segments: readonly Segment[]) =>
    segments.map((segment) => (segment.kind === "flow" ? "p" : "T")).join("") ||
    "(empty)";
  if (kinds(expected) !== kinds(actual)) {
    out.push({
      path,
      message: `blocks ${kinds(expected)} ≠ ${kinds(actual)}; tables ${tableShape(expected)} ≠ ${tableShape(actual)}`,
    });
    return;
  }
  let table = 0;
  expected.forEach((left, index) => {
    const right = actual[index];
    if (right === undefined) return;
    if (left.kind === "flow" && right.kind === "flow") {
      if (left.text !== right.text)
        out.push({ path, message: `text ${snippet(left.text, right.text)}` });
      return;
    }
    if (left.kind !== "table" || right.kind !== "table") return;
    const tablePath = `${path}/t${table}`;
    table += 1;
    if (left.rows.length !== right.rows.length) {
      out.push({
        path: tablePath,
        message: `rows ${left.rows.length} ≠ ${right.rows.length}`,
      });
    }
    left.rows.forEach((row, rowIndex) => {
      const other = right.rows[rowIndex];
      if (other === undefined || out.length >= 8) return;
      const rowPath = `${tablePath}/r${rowIndex}`;
      const grid = (value: RowSignature) =>
        `${value.before}|${value.cells.map((cell) => `${cell.span}${cell.merge[0]}`).join(",")}|${value.after}`;
      if (grid(row) !== grid(other)) {
        out.push({
          path: rowPath,
          message: `grid ${grid(row)} ≠ ${grid(other)}`,
        });
        return;
      }
      row.cells.forEach((cell, cellIndex) => {
        const otherCell = other.cells[cellIndex];
        if (otherCell !== undefined)
          diffSegments(
            cell.content,
            otherCell.content,
            `${rowPath}/c${cellIndex}`,
            out,
          );
      });
    });
  });
};

const sameLocation = (
  left: AnchorLocation | undefined,
  right: AnchorLocation | undefined,
): boolean => {
  if (left === undefined) return true;
  if (right === undefined) return false;
  if (left.removed || right.removed) return true;
  return left.path === right.path && left.offset === right.offset;
};

/**
 * Differences between an expected and an actual signature, empty when they
 * match. Anchors the expected side has must exist, at the same place unless
 * either side read them in removed content; extra anchors are not checked.
 */
export const diffStructure = (
  expected: StructureSignature,
  actual: StructureSignature,
): StructureMismatch[] => {
  const out: StructureMismatch[] = [];
  diffSegments(expected.main, actual.main, "main", out);
  if (expected.notes.length !== actual.notes.length)
    out.push({
      path: "notes",
      message: `notes ${expected.notes.length} ≠ ${actual.notes.length}`,
    });
  expected.notes.forEach((note, index) => {
    const other = actual.notes[index];
    if (other !== undefined) diffSegments(note, other, `note${index}`, out);
  });
  for (const [key, anchor] of expected.anchors) {
    if (out.length >= 8) break;
    const other = actual.anchors.get(key);
    if (other === undefined) {
      out.push({ path: key, message: "anchor lost" });
      continue;
    }
    for (const edge of ["start", "end"] as const) {
      if (!sameLocation(anchor[edge], other[edge]))
        out.push({
          path: key,
          message: `anchor ${edge} ${JSON.stringify(anchor[edge])} ≠ ${JSON.stringify(other[edge])}`,
        });
    }
  }
  return out;
};

export const describeMismatches = (
  mismatches: readonly StructureMismatch[],
): string =>
  mismatches.map(({ path, message }) => `${path}: ${message}`).join(" | ");
