// Where the blocks a batch puts beside an anchor land, and in what order.
//
// Every block insertion of a batch (paragraphs, tables, signature tables)
// names a gap between blocks, read once as accepting every change leaves the
// document (`insertionGap`), and lands in it in the order the batch names it
// (`InsertionGapOrder`). Both hold in every mode: applied directly, as
// tracked changes and as suggestions, so accepting leaves the blocks of one
// gap in the order applying them directly does, whatever order the batch
// runs them in and wherever a pending change sends the first one.

import type { Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";

import {
  blockWithItsTextBoxesBefore,
  endOfParagraphWithItsTextBoxes,
} from "./anchoredTextBoxes";
import { paragraphGoes, tableGoes } from "./tableRunIn";

const isTable = (node: PMNode): boolean =>
  node.type.spec["tableRole"] === "table";

/** Whether accepting every change removes `block` whole. */
const goesWhole = (block: PMNode): boolean =>
  isTable(block)
    ? tableGoes(block, { mode: "accept" })
    : paragraphGoes(block, "accept");

/**
 * The gap a block put on `side` of the block at `boundary` lands in: right
 * beside that block, where the batch named it, also when a paragraph beside
 * it is pending deletion. Rejecting that deletion then leaves the block on
 * the side it was put. Tables pending deletion right before `boundary` are
 * the exception: a block put before `boundary` lands before them, so blocks
 * put on either side of them keep the batch's order, as they do once the
 * tables are removed directly. A paragraph pending deletion in front of those
 * tables parts the two sides again, so there the block stays beside its own.
 */
export const insertionGap = (
  doc: PMNode,
  boundary: number,
  side: "before" | "after",
): number => {
  if (side === "after") return boundary;
  let at = boundary;
  let block = blockWithItsTextBoxesBefore(doc.resolve(at));
  while (block !== null && isTable(block.node) && goesWhole(block.node)) {
    at = block.position;
    block = blockWithItsTextBoxesBefore(doc.resolve(at));
  }
  return block !== null && goesWhole(block.node) ? boundary : at;
};

/**
 * Where the gap a block lands in at `boundary` ends: past the blocks right
 * after it that accepting removes whole. Accepted, the gap is one place, so
 * a batch orders what it puts or edits anywhere in it as at that place, as
 * it does once those blocks are removed directly.
 */
export const insertionGapEnd = (doc: PMNode, boundary: number): number => {
  let at = boundary;
  for (
    let block = doc.resolve(at).nodeAfter;
    block !== null && !block.isInline && goesWhole(block);
    block = doc.resolve(at).nodeAfter
  ) {
    at =
      block.type.name === "paragraph"
        ? endOfParagraphWithItsTextBoxes(doc, at)
        : at + block.nodeSize;
  }
  return at;
};

type Landed = {
  /** Where in the batch it was named: its input index. */
  order: number;
  from: number;
  to: number;
  /** The transaction's step count `from` and `to` are read at. */
  steps: number;
};

/** The blocks a batch has put into each gap so far, in the order it names them. */
export class InsertionGapOrder {
  // By the gap's position in the document the batch read. A block lands next
  // to the blocks of its gap already in, by the order the batch names them:
  // right after the last one named before it, else right before the first
  // one named after it. Only the first block of a gap to run lands where its
  // own placement puts it. The batch runs its operations in an order of its
  // own (right to left, a retraction before a table it places), so no
  // position read before it ran can say this.
  readonly #gaps = new Map<number, Landed[]>();

  landing(
    tr: Transaction,
    gap: number,
    orders: readonly number[],
    container: number,
  ): number | undefined {
    // Where blocks the batch names at ascending `orders` go into `gap`,
    // undefined while none of it is in; `container` is a position in the
    // container the gap is in.
    const first = orders[0];
    const last = orders.at(-1);
    if (first === undefined || last === undefined) return undefined;
    const $container = tr.doc.resolve(container);
    let before: { order: number; at: number } | undefined;
    let after: { order: number; at: number } | undefined;
    for (const landed of this.#gaps.get(gap) ?? []) {
      const mapping = tr.mapping.slice(landed.steps);
      const from = mapping.map(landed.from, 1);
      const to = mapping.map(landed.to, -1);
      // Removed since, or moved out of the gap's container.
      if (to <= from || !tr.doc.resolve(from).sameParent($container)) continue;
      if (landed.order < first && (!before || landed.order > before.order))
        before = { order: landed.order, at: to };
      if (landed.order > last && (!after || landed.order < after.order))
        after = { order: landed.order, at: from };
    }
    return before?.at ?? after?.at;
  }

  holdsBlockIn(tr: Transaction, from: number, to: number): boolean {
    // Whether a block the batch put in starts at `from` or after it, before
    // `to`, in `tr.doc`.
    for (const entries of this.#gaps.values()) {
      for (const landed of entries) {
        const mapping = tr.mapping.slice(landed.steps);
        const start = mapping.map(landed.from, 1);
        if (mapping.map(landed.to, -1) <= start) continue;
        if (start >= from && start < to) return true;
      }
    }
    return false;
  }

  record(
    tr: Transaction,
    gap: number,
    landed: readonly { order: number; size: number }[],
    at: number,
  ): void {
    // The blocks just put at `at`, in document order.
    const entries = this.#gaps.get(gap) ?? [];
    let from = at;
    for (const { order, size } of landed) {
      entries.push({
        order,
        from,
        to: from + size,
        steps: tr.mapping.maps.length,
      });
      from += size;
    }
    this.#gaps.set(gap, entries);
  }
}
