import type {
  BlockContent,
  Document,
  Endnote,
  Footnote,
  SectionProperties,
} from "../../model/document";
import { equalForStaleness } from "../equality";
import { idKey } from "../ids";
import { childNodes, fieldResultOf, type InlineNode } from "../leaves";
import { changedListBounds } from "../listSplice";
import type { DocumentOp } from "../types";
import { BATCH_REJECTION_REASONS, BatchRejection } from "./envelope";

type Parts = Map<string, unknown[]>;
const UNKNOWN = "*";

const add = (parts: Parts, key: string, value: unknown) => {
  const values = parts.get(key) ?? [];
  values.push(value);
  parts.set(key, values);
};

const bindings = (parts: Parts, section?: SectionProperties) => {
  for (const ref of section?.headerReferences ?? [])
    add(parts, `headers:${ref.rId}`, ref);
  for (const ref of section?.footerReferences ?? [])
    add(parts, `footers:${ref.rId}`, ref);
};

const changedRoots = <T>(
  a: readonly T[],
  b: readonly T[],
  visit: (value: T, peer: T | undefined) => void,
) => {
  if (a === b) return;
  const { start, previousEnd } = changedListBounds(a, b);
  for (let i = start; i < previousEnd; i++) {
    const item = a.at(i);
    if (item !== undefined && item !== b.at(i)) visit(item, b.at(i));
  }
};

// Inspect only changed roots. A nested paragraph identifies the contents of
// a cell or text box even when a decision names only its outermost host.
const collect = (
  parts: Parts,
  nodes: readonly (InlineNode | BlockContent)[],
  nested = false,
  peer?: BlockContent,
): void => {
  for (const node of nodes) {
    if (node.type === "blockSdt" || node.type === "inlineSdt") {
      const { id, checked, dropdownLastValue, dateValueISO } = node.properties;
      if (id !== undefined)
        add(parts, `control:${id}`, [checked, dropdownLastValue, dateValueISO]);
    }
    switch (node.type) {
      case "paragraph":
        bindings(parts, node.sectionProperties);
        if (nested)
          add(parts, node.paraId ? `p:${idKey(node.paraId)}` : UNKNOWN, node);
        collect(parts, node.content);
        break;
      case "table": {
        const rows = peer?.type === "table" ? peer.rows : [];
        changedRoots(node.rows, rows, (row, other) =>
          changedRoots(row.cells, other?.cells ?? [], (cell, mate) =>
            changedRoots(cell.content, mate?.content ?? [], (child, next) =>
              collect(parts, [child], true, next),
            ),
          ),
        );
        break;
      }
      case "blockCustomXml":
      case "blockSdt":
        collect(parts, node.content, nested);
        break;
      case "shape":
        if (node.shape.textBody)
          collect(parts, node.shape.textBody.content, true);
        else add(parts, "shape", node);
        break;
      case "drawing":
        add(parts, `image:${node.image.rId ?? ""}`, node);
        break;
      case "commentReference":
        add(parts, `comment:${node.id}`, node);
        break;
      case "simpleField":
      case "complexField":
      case "inlineWrapper":
      case "inlineSdt":
      case "run":
      case "hyperlink":
      case "moveFrom":
      case "moveTo":
      case "insertion":
      case "deletion":
        collect(parts, fieldResultOf(node) ?? childNodes(node) ?? []);
        break;
      // Notes are compared by their surviving stories, including shared references.
      case "footnoteRef":
      case "endnoteRef":
      case "noteMarker":
      case "text":
      case "tab":
      case "break":
      case "symbol":
      case "fieldChar":
      case "instrText":
      case "softHyphen":
      case "noBreakHyphen":
      case "renderedPageBreak":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
      case "mathEquation":
      case "preservedBlock":
      case "preservedInline":
      case "preservedXml":
        break;
      default: {
        const unknown: never = node;
        add(parts, UNKNOWN, unknown);
      }
    }
  }
};

const partsIn = ({ package: a }: Document, { package: b }: Document) => {
  const parts: Parts = new Map();
  if (a.document.finalSectionProperties !== b.document.finalSectionProperties)
    bindings(parts, a.document.finalSectionProperties);
  changedRoots(a.document.content, b.document.content, (node, peer) =>
    collect(parts, [node], false, peer),
  );
  changedRoots(
    a.document.comments ?? [],
    b.document.comments ?? [],
    (comment) => {
      add(parts, `comment:${comment.id}`, comment);
      if (comment.parentId !== undefined)
        add(parts, `thread:${comment.parentId}`, comment);
      collect(parts, comment.content);
    },
  );
  for (const kind of ["footnotes", "endnotes"] as const) {
    changedRoots<Footnote | Endnote>(a[kind] ?? [], b[kind] ?? [], (note) => {
      add(parts, `${kind}:${note.id}`, note);
      collect(parts, note.content, true);
    });
  }
  for (const kind of ["headers", "footers"] as const) {
    if (a[kind] === b[kind]) continue;
    for (const [id, body] of a[kind] ?? []) {
      if (body === b[kind]?.get(id)) continue;
      add(parts, `${kind}:${id}`, body);
      collect(parts, body.content);
    }
  }
  return parts;
};

/** Compare a complete batch. A reference can move and keep its story. */
export const dependentChanges = (
  before: Document,
  after: Document,
  ops: readonly DocumentOp[] = [],
  retired?: ReadonlySet<string>,
) => {
  const old = partsIn(before, after);
  const next = partsIn(after, before);
  const changed: string[] = [];
  const removed = new Set<string>();
  for (const key of new Set([...old.keys(), ...next.keys()])) {
    const previous = old.get(key) ?? [],
      current = next.get(key) ?? [];
    if (equalForStaleness(previous, current)) continue;
    // A reply changes the thread, but removing it leaves the anchor.
    if (key.startsWith("thread:")) {
      changed.push(key.replace("thread:", "comment:"));
      continue;
    }
    changed.push(key);
    if (
      key === UNKNOWN ||
      retired?.has(key) ||
      current.length < previous.length
    )
      removed.add(key);
  }
  // A paragraph join retires an identity but keeps the contents.
  for (const op of ops) {
    if (op.type !== "joinBlocks") continue;
    const first = op.survivor === "first";
    const kept = first ? op.blockId : op.nextBlockId;
    const former = `p:${idKey(first ? op.nextBlockId : op.blockId)}`;
    if (!retired?.has(former) && next.has(`p:${idKey(kept)}`))
      removed.delete(former);
  }
  return { changed, removed };
};

export const removalConflict = (
  removed: ReadonlySet<string>,
  changed: readonly string[],
) => {
  if (
    removed.has(UNKNOWN) ||
    (removed.size > 0 &&
      changed.some((key) => key === UNKNOWN || removed.has(key)))
  )
    return new BatchRejection({
      reason: BATCH_REJECTION_REASONS.CONFLICT,
      message: "Another editor changed content this edit would remove.",
    });
  return undefined;
};
