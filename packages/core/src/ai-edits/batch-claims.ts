/**
 * Which operations of one batch may not share their targets.
 *
 * A batch resolves every operation against the document as it was read and
 * applies them from the end of the document backwards, so an operation never
 * moves the positions an earlier-placed one resolved to. That holds only while
 * the operations' targets are disjoint. Two operations on the same stretch of
 * text, or an operation inside a paragraph another one deletes, rewrites,
 * splits or merges away, are applied against coordinates the first one has
 * already invalidated — and the second then edits whatever now sits there,
 * which can be a paragraph neither operation named.
 *
 * Each operation therefore states what it claims before anything is applied,
 * and the later of two operations whose claims conflict is refused
 * (`overlappingOperation`). The caller re-reads the document after the batch
 * and sends the refused operation again against the result. What remains
 * applies exactly as the same operations applied one at a time, from the end
 * of the document backwards, would.
 *
 * Positions are the ones the batch resolved against. A block is keyed by the
 * position before its node.
 */

/** Equal snapshot coordinates execute in reverse input order. */
export const compareBatchTieOrder = (
  leftIndex: number,
  rightIndex: number,
): number => rightIndex - leftIndex;

type PositionRange = { from: number; to: number };
/** A table cell's range and the grid columns it spans, `left` to `right`. */
export type SpannedCell = PositionRange & { left: number; right: number };

/** A paragraph before a deleted one that ends its container; see `paragraphsBefore`. */
type ParagraphBefore = {
  block: number;
  /** Its break is not already pending deletion. */
  keepsBreak: boolean;
};

/** The text an operation rewrites (`text`), only marks (`annotation`), or breaks (`split`). */
type InlineClaim = {
  type: "text" | "annotation" | "split";
  block: number;
  from: number;
  to: number;
};

export type BatchClaim =
  | InlineClaim
  /** Every character of the block: `replaceBlock` changing its text. */
  | { type: "rewriteBlock"; block: number }
  /** The block's paragraph properties, and nothing of its text. */
  | { type: "paragraphProperties"; block: number }
  | {
      type: "deleteBlock";
      block: number;
      /** Where the node ends. */
      end: number;
      /**
       * The paragraph survives, emptied: it ends its container. A block the
       * batch inserts at `end` lands first (the batch runs backwards), so the
       * paragraph no longer ends anything when the deletion runs and goes as
       * any other does — see `followedByInsertion`.
       */
      keepsParagraph: boolean;
      /** The paragraph ends its container, before anything the batch adds. */
      endsContainer: boolean;
      /**
       * Tracked, the paragraphs before one that ends its container, nearest
       * first, up to the container's start or a block that is not one. The
       * nearest the batch keeps, when its break stays, is the one whose break
       * the deletion retires: accepting runs it into this paragraph with its
       * own properties, as applied directly this one goes. Empty applied
       * directly, and for a paragraph that ends nothing.
       */
      paragraphsBefore: readonly ParagraphBefore[];
    }
  /**
   * Joins `block` with the block starting at `next`, where `block` ends.
   * Applied directly the two nodes become one while the batch is still
   * applying (`joinsNow`); tracked, only `block`'s paragraph mark is marked
   * deleted and both paragraphs stay as they are until the change is accepted.
   */
  | {
      type: "merge";
      block: number;
      next: number;
      joinsNow: boolean;
      /**
       * The merge sets the merged paragraph's properties
       * (`mergedParagraphProperties`). Which paragraph takes them depends on
       * the break: `block` when the join lands now (applied directly, or a
       * pending inserted break retracted), `next`, whose mark survives
       * acceptance, when the break stays pending. Either paragraph's other
       * property edits therefore conflict with it, in both modes.
       */
      setsProperties: boolean;
    }
  /** A new block between two others, at `at`. */
  | { type: "insertion"; at: number }
  /**
   * A table, a row or a column's cells, removed. A removed row or column
   * leaves the table to the other structural operations of the batch; a
   * removed table leaves nothing to them. A removed column also names the
   * wider cells it runs through (`spanned`, by grid columns), which go once
   * the batch removes every column they span.
   */
  | {
      type: "tableRemoval";
      table: number;
      wholeTable: boolean;
      axis: "row" | "column" | "table";
      ranges: readonly PositionRange[];
      column?: { index: number; spanned: readonly SpannedCell[] };
    }
  /**
   * Any other change to a table's grid: rows or columns added, cells merged or
   * split. A merge also names the blank cells it folds into its first one
   * (`folded`, empty for every other change). Tracked, a merge folds only
   * blank cells, since the record moves no content; applied directly, it
   * moves whatever they hold. Another operation of the batch writing into one
   * would let the merge apply in one mode and not the other, so nothing else
   * may claim them.
   */
  | {
      type: "tableStructure";
      table: number;
      axis: "row" | "column" | "cell";
      folded: readonly PositionRange[];
    }
  | { type: "unclaimed" };

type BlockRole =
  | { kind: InlineClaim["type"]; claim: InlineClaim }
  | { kind: "rewriteBlock" | "paragraphProperties" }
  | {
      kind: "deleteBlock";
      keepsParagraph: boolean;
      endsContainer: boolean;
      paragraphsBefore: readonly ParagraphBefore[];
      /** Settled against the batch's other claims: see `retiresBreakBefore`. */
      retiresBreakBefore: boolean;
      /** The batch deletes every paragraph before this one in its container. */
      everyParagraphBeforeGoes: boolean;
    }
  /** The block a merge ends (`own`), or the one it pulls in (`next`). */
  | {
      kind: "mergeOwn" | "mergeNext";
      joinsNow: boolean;
      setsProperties: boolean;
    };

type BlockEntry = { operationId: string; role: BlockRole };

const blockRolesOf = (
  claim: BatchClaim,
): { block: number; role: BlockRole }[] => {
  switch (claim.type) {
    case "text":
    case "annotation":
    case "split":
      return [{ block: claim.block, role: { kind: claim.type, claim } }];
    case "rewriteBlock":
    case "paragraphProperties":
      return [{ block: claim.block, role: { kind: claim.type } }];
    case "deleteBlock":
      return [
        {
          block: claim.block,
          role: {
            kind: "deleteBlock",
            keepsParagraph: claim.keepsParagraph,
            endsContainer: claim.endsContainer,
            paragraphsBefore: claim.paragraphsBefore,
            retiresBreakBefore: false,
            everyParagraphBeforeGoes: false,
          },
        },
      ];
    case "merge":
      return [
        {
          block: claim.block,
          role: {
            kind: "mergeOwn",
            joinsNow: claim.joinsNow,
            setsProperties: claim.setsProperties,
          },
        },
        {
          block: claim.next,
          role: {
            kind: "mergeNext",
            joinsNow: claim.joinsNow,
            setsProperties: claim.setsProperties,
          },
        },
      ];
    default:
      return [];
  }
};

type DeleteBlockRole = Extract<BlockRole, { kind: "deleteBlock" }>;

/**
 * A deletion of the paragraph that ends its container, once the batch inserts
 * a block next to it. After it, the insertion lands first, the paragraph then
 * ends nothing, and it goes as any other — tracked, its mark is deleted into
 * the inserted block and its properties with it; directly, the node goes.
 * Before it, the paragraph the deletion retires the mark of is the inserted
 * one, a pending insertion, so retiring it joins the two and this paragraph
 * does not stay either.
 */
const followedByInsertion = (role: DeleteBlockRole): DeleteBlockRole => ({
  ...role,
  keepsParagraph: false,
});

const isPoint = ({ from, to }: PositionRange): boolean => from === to;

/**
 * Two stretches of one block conflict when they overlap, or start at the same
 * position: applied from the end backwards, the one applied second would then
 * find the first one's text where its own range begins. Two insertions at one
 * point are the exception — each writes new text and keeps the other's order.
 */
const inlineRangesConflict = (
  left: PositionRange,
  right: PositionRange,
): boolean =>
  (left.from < right.to && right.from < left.to) ||
  (left.from === right.from && !(isPoint(left) && isPoint(right)));

const contains = (outer: PositionRange, inner: PositionRange): boolean =>
  outer.from <= inner.from && inner.to <= outer.to;

/** Whether two claims on the SAME block conflict; symmetric. */
/**
 * Which of two roles the rules below are written from: the one ranked
 * higher is put on the left, so each pair is decided in one place.
 */
const ROLE_RANK: Record<BlockRole["kind"], number> = {
  deleteBlock: 4,
  rewriteBlock: 3,
  mergeOwn: 2,
  mergeNext: 2,
  paragraphProperties: 1,
  split: 0,
  text: 0,
  annotation: 0,
};

const rolesConflict = (left: BlockRole, right: BlockRole): boolean => {
  if (ROLE_RANK[right.kind] > ROLE_RANK[left.kind]) {
    return rolesConflict(right, left);
  }
  switch (left.kind) {
    case "deleteBlock":
      switch (right.kind) {
        // A property edit of the block runs before its deletion
        // (`orderAddressingBeforeRemoval`) and formats a paragraph that then
        // goes. A container's last paragraph keeps its own rules: one that
        // stays emptied is still a paragraph to format; one that goes into
        // the paragraph before (applied directly, or tracked through the
        // break the deletion retires) takes that one's properties, which a
        // format of it would contradict. So does one left by deleting every
        // paragraph before it too: a direct batch refuses that deletion, and
        // accepting a tracked one would lose the format.
        case "paragraphProperties":
          return (
            left.endsContainer &&
            (!left.keepsParagraph ||
              left.retiresBreakBefore ||
              left.everyParagraphBeforeGoes)
          );
        // A merge into the deleted block joins across it, in either mode, as
        // one at a time: tracked, across its deleted mark; applied directly,
        // into whatever follows once it is gone. Where nothing does (the
        // deletions run to the story's end), the merge itself is refused.
        case "mergeNext":
          return false;
        default:
          return true;
      }
    case "rewriteBlock":
      switch (right.kind) {
        case "paragraphProperties":
        case "mergeNext":
          return false;
        // Tracked, the merge marks the paragraph's break and the rewrite its
        // words, and the two compose. Applied directly, the join lands first
        // and "the whole block" the rewrite names is no longer one paragraph.
        case "mergeOwn":
          return right.joinsNow;
        default:
          return true;
      }
    case "mergeOwn":
      switch (right.kind) {
        // A merge that sets the merged paragraph's properties is a property
        // edit of that paragraph as well: two of them run backwards, so the
        // earlier would land last, where one at a time the later one wins.
        case "paragraphProperties":
          return left.setsProperties;
        case "text":
        case "annotation":
        // A chain: this block's merge and the one merging into it.
        case "mergeNext":
          return false;
        default:
          return true;
      }
    case "mergeNext":
      // A property edit of the joined paragraph runs before the merge that
      // takes it away (`orderAddressingBeforeRemoval`), and the merge then
      // gives the merged paragraph the first one's properties in either
      // mode: applied directly the join keeps them, tracked the joined
      // paragraph takes them with the removed break. Its text, its own break
      // and its own merge (a chain) survive either way. A merge that sets the
      // merged paragraph's properties is a second property edit of it, and
      // conflicts.
      return right.kind === "paragraphProperties" && left.setsProperties;
    case "paragraphProperties":
      // Two property edits of one paragraph run from the end backwards, so the
      // earlier one would land last and override the later one; tracked, the
      // first to land leaves a pending property change the other cannot stack
      // on. The later one is refused, in either mode.
      return right.kind === "split" || right.kind === "paragraphProperties";
    case "split":
    case "text":
    case "annotation": {
      if (right.kind === "paragraphProperties") {
        return left.kind === "split";
      }
      if (
        right.kind !== "split" &&
        right.kind !== "text" &&
        right.kind !== "annotation"
      ) {
        // Every other kind was turned to the left above.
        return true;
      }
      // One paragraph break per block and batch: two splits would each set
      // the properties of a half the other one moves.
      if (left.kind === "split" && right.kind === "split") {
        return true;
      }
      // Marks move no position, so two of them never invalidate each other.
      if (left.kind === "annotation" && right.kind === "annotation") {
        return false;
      }
      // Annotations apply first, to the text as it was read (see the batch's
      // execution order), so one around an edit is an annotation of the text
      // the edit then rewrites, and the edit carries it as it carries any mark
      // around it. An annotation cut by an edit, or inside one, has no such
      // reading: part of what it names is gone.
      if (left.kind === "annotation" && contains(left.claim, right.claim)) {
        return false;
      }
      if (right.kind === "annotation" && contains(right.claim, left.claim)) {
        return false;
      }
      return inlineRangesConflict(left.claim, right.claim);
    }
  }
};

const insideAny = (
  ranges: readonly PositionRange[],
  position: number,
): boolean => ranges.some(({ from, to }) => from <= position && position < to);

const strictlyInsideAny = (
  ranges: readonly PositionRange[],
  position: number,
): boolean => ranges.some(({ from, to }) => from < position && position < to);

type TableRemovalClaim = Extract<BatchClaim, { type: "tableRemoval" }>;

/**
 * What a removal takes, given the removals accepted before it: a column's
 * own cells, and the wider cells whose every column it and the earlier
 * column removals of its table take between them.
 */
const removedRanges = (
  claim: TableRemovalClaim,
  earlier: readonly { claim: TableRemovalClaim }[],
): readonly PositionRange[] => {
  const { column } = claim;
  if (column === undefined || column.spanned.length === 0) return claim.ranges;
  const removed = new Set([column.index]);
  for (const { claim: other } of earlier)
    if (other.table === claim.table && other.column !== undefined)
      removed.add(other.column.index);
  const emptied = column.spanned.filter(({ left, right }) =>
    Array.from({ length: right - left }, (_, at) => left + at).every((at) =>
      removed.has(at),
    ),
  );
  return emptied.length === 0 ? claim.ranges : [...claim.ranges, ...emptied];
};

/**
 * The claims of the operations a batch has accepted so far, indexed so a
 * batch of thousands of operations checks each one against its neighbours
 * rather than against every other operation.
 */
export class BatchClaims {
  private readonly blocks = new Map<number, BlockEntry[]>();
  private readonly insertions = new Map<number, string>();
  private readonly joins = new Map<number, string>();
  private readonly removals: {
    operationId: string;
    claim: TableRemovalClaim;
  }[] = [];
  /** Accepted merges' folded cells; see the `tableStructure` claim. */
  private readonly folds: {
    operationId: string;
    ranges: readonly PositionRange[];
  }[] = [];
  private readonly tables = new Map<number, string>();
  private readonly rowInsertions = new Map<number, string>();
  private readonly columnInsertions = new Map<number, string>();
  /** Accepted deletions that keep their paragraph, by where the paragraph starts and ends. */
  private readonly keptParagraphs = new Map<
    number,
    { block: number; operationId: string }
  >();

  /**
   * Whether a tracked deletion of a paragraph that ends its container retires
   * the break of the paragraph before, given the claims accepted so far: the
   * nearest paragraph before it the batch does not delete keeps its break,
   * and no merge of the batch deletes that break first.
   */
  private retiresBreakBefore(role: DeleteBlockRole): boolean {
    for (const { block, keepsBreak } of role.paragraphsBefore) {
      const entries = this.blocks.get(block) ?? [];
      if (entries.some((entry) => entry.role.kind === "deleteBlock")) {
        continue;
      }
      return (
        keepsBreak && !entries.some((entry) => entry.role.kind === "mergeOwn")
      );
    }
    return false;
  }

  /** `role` with what it takes from the batch's other claims settled. */
  private settled(role: BlockRole): BlockRole {
    return role.kind === "deleteBlock"
      ? {
          ...role,
          retiresBreakBefore: this.retiresBreakBefore(role),
          everyParagraphBeforeGoes:
            role.paragraphsBefore.length > 0 &&
            role.paragraphsBefore.every(({ block }) =>
              (this.blocks.get(block) ?? []).some(
                (entry) => entry.role.kind === "deleteBlock",
              ),
            ),
        }
      : role;
  }

  /** `claim`'s roles, given the insertions accepted so far. */
  private rolesOf(claim: BatchClaim): { block: number; role: BlockRole }[] {
    return blockRolesOf(claim).map(({ block, role }) =>
      role.kind === "deleteBlock" &&
      role.keepsParagraph &&
      claim.type === "deleteBlock" &&
      (this.insertions.has(claim.end) || this.insertions.has(claim.block))
        ? { block, role: followedByInsertion(role) }
        : { block, role },
    );
  }

  /**
   * The operation an insertion at `at` conflicts with through a deletion it
   * would stop keeping its paragraph: one the deleted paragraph then no
   * longer allows.
   */
  private conflictOfFollowing(at: number): string | null {
    const kept = this.keptParagraphs.get(at);
    if (kept === undefined) {
      return null;
    }
    const entries = this.blocks.get(kept.block) ?? [];
    const deletion = entries.find(
      ({ operationId }) => operationId === kept.operationId,
    );
    if (deletion?.role.kind !== "deleteBlock") {
      return null;
    }
    const followed = followedByInsertion(deletion.role);
    return (
      entries.find(
        ({ operationId, role }) =>
          operationId !== kept.operationId && rolesConflict(followed, role),
      )?.operationId ?? null
    );
  }

  /**
   * The id of an accepted operation `claim` conflicts with, or `null` when it
   * conflicts with none.
   */
  conflictOf(claim: BatchClaim): string | null {
    for (const { block, role: claimed } of this.rolesOf(claim)) {
      const role = this.settled(claimed);
      for (const entry of this.blocks.get(block) ?? []) {
        if (rolesConflict(this.settled(entry.role), role)) {
          return entry.operationId;
        }
      }
      const fold = this.foldAt(block);
      if (fold !== null) {
        return fold;
      }
      // Deleting a block that a removed row, column or table takes with it
      // anyway removes nothing twice: the two deletions compose.
      if (role.kind === "deleteBlock") {
        continue;
      }
      for (const removal of this.removals) {
        if (insideAny(removal.claim.ranges, block)) {
          return removal.operationId;
        }
      }
    }
    switch (claim.type) {
      case "merge":
        return this.insertions.get(claim.next) ?? null;
      case "insertion": {
        const join = this.joins.get(claim.at);
        if (join !== undefined) {
          return join;
        }
        // A paragraph anchored in a cell lands in that cell, which a merge
        // folds just as it folds the cell's own paragraph.
        const fold = this.folds.find(({ ranges }) =>
          strictlyInsideAny(ranges, claim.at),
        );
        if (fold !== undefined) {
          return fold.operationId;
        }
        const following = this.conflictOfFollowing(claim.at);
        if (following !== null) {
          return following;
        }
        const removal = this.removals.find(({ claim: removed }) =>
          strictlyInsideAny(removed.ranges, claim.at),
        );
        return removal?.operationId ?? null;
      }
      case "tableStructure":
        return (
          this.claimedInside(claim.folded) ??
          this.removals.find(
            ({ claim: removed }) =>
              insideAny(removed.ranges, claim.table) ||
              (removed.table === claim.table &&
                removed.axis !== claim.axis &&
                (removed.axis === "row" || removed.axis === "column")),
          )?.operationId ??
          this.removals.find(
            ({ claim: removed }) =>
              removed.wholeTable && removed.table === claim.table,
          )?.operationId ??
          null
        );
      case "tableRemoval": {
        const ranges = removedRanges(claim, this.removals);
        if (claim.axis === "row") {
          const columnInsertion = this.columnInsertions.get(claim.table);
          if (columnInsertion !== undefined) return columnInsertion;
        }
        if (claim.axis === "column") {
          const rowInsertion = this.rowInsertions.get(claim.table);
          if (rowInsertion !== undefined) return rowInsertion;
        }
        if (claim.wholeTable) {
          const structural = this.tables.get(claim.table);
          if (structural !== undefined) {
            return structural;
          }
        }
        for (const removal of this.removals) {
          if (
            insideAny(removal.claim.ranges, claim.table) ||
            insideAny(ranges, removal.claim.table) ||
            (removal.claim.table === claim.table &&
              (removal.claim.wholeTable ||
                claim.wholeTable ||
                removal.claim.axis !== claim.axis))
          ) {
            return removal.operationId;
          }
        }
        for (const [table, operationId] of this.tables) {
          if (strictlyInsideAny(ranges, table)) {
            return operationId;
          }
        }
        for (const [block, entries] of this.blocks) {
          const editor = entries.find(
            ({ role }) => role.kind !== "deleteBlock",
          );
          if (editor !== undefined && insideAny(ranges, block)) {
            return editor.operationId;
          }
        }
        for (const [at, operationId] of this.insertions) {
          if (strictlyInsideAny(ranges, at)) {
            return operationId;
          }
        }
        return null;
      }
      default:
        return null;
    }
  }

  /** The accepted merge whose folded cells hold `position`. */
  private foldAt(position: number): string | null {
    return (
      this.folds.find(({ ranges }) => insideAny(ranges, position))
        ?.operationId ?? null
    );
  }

  /**
   * An accepted operation that claims anything inside `ranges`, the blank
   * cells a merge folds: the cell's own paragraph, or a paragraph inserted
   * in the cell, which lands in it.
   */
  private claimedInside(ranges: readonly PositionRange[]): string | null {
    if (ranges.length === 0) {
      return null;
    }
    for (const [block, entries] of this.blocks) {
      const entry = entries[0];
      if (entry !== undefined && insideAny(ranges, block)) {
        return entry.operationId;
      }
    }
    for (const [at, operationId] of this.insertions) {
      if (strictlyInsideAny(ranges, at)) {
        return operationId;
      }
    }
    return null;
  }

  add(operationId: string, claim: BatchClaim): void {
    for (const { block, role } of this.rolesOf(claim)) {
      const entries = this.blocks.get(block);
      if (entries) {
        entries.push({ operationId, role });
      } else {
        this.blocks.set(block, [{ operationId, role }]);
      }
      if (
        claim.type === "deleteBlock" &&
        role.kind === "deleteBlock" &&
        role.keepsParagraph
      ) {
        this.keptParagraphs.set(claim.end, { block, operationId });
        this.keptParagraphs.set(claim.block, { block, operationId });
      }
    }
    switch (claim.type) {
      case "merge":
        this.joins.set(claim.next, operationId);
        break;
      case "insertion": {
        if (!this.insertions.has(claim.at)) {
          this.insertions.set(claim.at, operationId);
        }
        const kept = this.keptParagraphs.get(claim.at);
        if (kept !== undefined) {
          this.keptParagraphs.delete(claim.at);
          for (const entry of this.blocks.get(kept.block) ?? []) {
            if (
              entry.operationId === kept.operationId &&
              entry.role.kind === "deleteBlock"
            ) {
              entry.role = followedByInsertion(entry.role);
            }
          }
        }
        break;
      }
      case "tableStructure":
        if (claim.folded.length > 0) {
          this.folds.push({ operationId, ranges: claim.folded });
        }
        if (!this.tables.has(claim.table)) {
          this.tables.set(claim.table, operationId);
        }
        if (claim.axis === "row" && !this.rowInsertions.has(claim.table)) {
          this.rowInsertions.set(claim.table, operationId);
        }
        if (
          claim.axis === "column" &&
          !this.columnInsertions.has(claim.table)
        ) {
          this.columnInsertions.set(claim.table, operationId);
        }
        break;
      case "tableRemoval":
        this.removals.push({
          operationId,
          claim: { ...claim, ranges: removedRanges(claim, this.removals) },
        });
        if (!this.tables.has(claim.table)) {
          this.tables.set(claim.table, operationId);
        }
        break;
      default:
        break;
    }
  }
}
