/**
 * The batch contract as single calls. Every operation of a listed sequence is
 * bound against the snapshot the sequence was read at, restated against the
 * document the operations before it left, and sent alone. What the sequence
 * does as one batch is what this replay does.
 *
 * The replay knows each earlier call only through what a caller sees: its
 * result, its receipt's `paragraphIdentity`, and the document read back.
 * It follows every snapshot character to where it stands now, so an offset or
 * range follows its words through a join or split; it follows every snapshot
 * paragraph and table to where it stands now, or knows it gone. An insertion
 * beside a joined paragraph goes beside the paragraph that holds its words;
 * one beside a deleted paragraph lands in the hole it left. It imports nothing
 * from either engine (`folio-replay-oracle` lint rule).
 *
 * Anything outside `ADDRESS_KINDS` panics instead of guessing.
 */
import { panic } from "better-result";

import {
  FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
  type FolioAIBlock,
  type FolioAIEditSnapshot,
  type FolioDocumentOperation,
  type FolioDocumentOperationBatchInput,
  type FolioDocumentOperationMode,
  type FolioDocumentOperationResult,
  type FolioEditableDocumentStoryHandle,
  hashFolioAIBlockText,
} from "@stll/folio-core/server";

// Paragraph ids are hexadecimal. Keep this comparison independent of the engine.
const idKey = (id: string) => id.toUpperCase();

type RevisionStamp = { date: string; idSeed: number };

/** What a replay sends to: a reviewer, or any session that reads and applies like one. */
export type ReplayTarget = {
  getContent(): readonly FolioAIBlock[];
  snapshot(): FolioAIEditSnapshot;
  toDocument?: () => { package: unknown };
  snapshotStory?: (
    story: FolioEditableDocumentStoryHandle,
  ) => FolioAIEditSnapshot | null;
  applyDocumentOperations(
    batch: FolioDocumentOperationBatchInput,
    options: {
      snapshot: FolioAIEditSnapshot;
      undefinedReferences: "refuse";
      revisionStamp?: RevisionStamp;
    },
  ): FolioDocumentOperationResult;
  applyDocumentOperationsToStory?: (options: {
    story: FolioEditableDocumentStoryHandle;
    batch: FolioDocumentOperationBatchInput;
    snapshot: FolioAIEditSnapshot;
    undefinedReferences: "refuse";
    revisionStamp?: RevisionStamp;
  }) => FolioDocumentOperationResult;
};

/** How an operation names where it acts: a paragraph, a range, a point, or a gap. */
const ADDRESS_KINDS = {
  replaceBlock: "block",
  deleteBlock: "block",
  mergeBlockWithNext: "block",
  setBlockParagraphProperties: "block",
  commentOnBlock: "block",
  replaceRange: "range",
  formatRange: "range",
  commentOnRange: "range",
  replaceInBlock: "range",
  deleteNote: "range",
  splitBlock: "offset",
  insertBeforeBlock: "gap",
  insertAfterBlock: "gap",
  insertTable: "gap",
  insertSignatureTable: "gap",
} as const satisfies Partial<
  Record<FolioDocumentOperation["type"], "block" | "range" | "offset" | "gap">
>;

type ModeledOperation = Extract<
  FolioDocumentOperation,
  { type: keyof typeof ADDRESS_KINDS }
>;

const isModeled = (
  operation: FolioDocumentOperation,
): operation is ModeledOperation =>
  Object.hasOwn(ADDRESS_KINDS, operation.type);

type ParagraphIdentity = NonNullable<
  FolioDocumentOperationResult["applied"][number]["paragraphIdentity"]
>;

/** One listed operation as its single call left it. */
export type ReplayOutcome =
  | {
      id: string;
      status: "applied";
      paragraphIdentity?: ParagraphIdentity;
      revisionIds?: readonly number[];
      suggestionId?: string;
    }
  | { id: string; status: "skipped"; reason: string };

/**
 * Why the replay skips an operation without sending it: what it names is
 * gone, so a single call naming it would find no block.
 */
export const GONE_REASON = "missingBlock";

/** A character: where it stood in the snapshot (null when written since), and whether a pending deletion hides it. */
type Character = {
  origin: { key: string; offset: number } | null;
  deleted: boolean;
};

type ParagraphEntry = {
  kind: "paragraph";
  key: string;
  id: string;
  container: string;
  characters: Character[];
};

type TableEntry = {
  kind: "table";
  key: string;
  container: string;
  cellKeys: string[];
};

type TrackedEntry = ParagraphEntry | TableEntry;

/**
 * What became of a block that is gone. A deleted one leaves a hole: the
 * blocks right before and after it in its container when it went. A joined
 * paragraph lives on in the paragraph that holds its words, as its receipt says.
 */
type Gone =
  | {
      type: "deleted";
      container: string;
      before: string | undefined;
      after: string | undefined;
    }
  | { type: "joined"; into: string };

type Gap = {
  side: "before" | "after";
  id: string;
  besideTable: boolean;
};

type BoundOperation = {
  operation: ModeledOperation;
  snapshotBlockId: string;
  boundRange?: { start: number; end: number };
  boundPoint?: number;
  preSkip?: string;
};

const blockIdOf = (operation: ModeledOperation): string => {
  switch (operation.type) {
    case "replaceRange":
    case "formatRange":
    case "commentOnRange":
      return operation.range.blockId;
    default:
      return operation.blockId;
  }
};

const collectTextBoxContainers = (doc: unknown): Map<string, string> => {
  const byParaId = new Map<string, string>();
  let nextBox = 0;
  const walk = (node: unknown, boxKey: string | undefined): void => {
    if (node === null || node === undefined || typeof node !== "object") return;
    if (node instanceof Map) {
      for (const v of node.values()) walk(v, boxKey);
      return;
    }
    if (Array.isArray(node)) {
      for (const item of node) walk(item, boxKey);
      return;
    }
    const entries = Object.entries(node);
    let nodeType: unknown;
    let shapeType: unknown;
    let textBody: unknown;
    let paraId: unknown;
    for (const [k, v] of entries) {
      if (k === "type") nodeType = v;
      else if (k === "shapeType") shapeType = v;
      else if (k === "textBody") textBody = v;
      else if (k === "paraId") paraId = v;
    }
    if (
      shapeType === "textBox" &&
      typeof textBody === "object" &&
      textBody !== null
    ) {
      const innerKey = `tb:${String(nextBox++)}`;
      walk(textBody, innerKey);
      return;
    }
    if (
      boxKey !== undefined &&
      nodeType === "paragraph" &&
      typeof paraId === "string"
    ) {
      byParaId.set(idKey(paraId), boxKey);
    }
    for (const [k, v] of entries) {
      if (k === "originalBuffer" || k === "readerCaptures") continue;
      walk(v, boxKey);
    }
  };
  walk(doc, undefined);
  return byParaId;
};

const textBoxPrefixOf = (
  block: FolioAIBlock,
  textBoxByParaId?: ReadonlyMap<string, string>,
): string => {
  const fromDoc = textBoxByParaId?.get(idKey(block.id));
  const fromPath = (block.containerPath ?? [])
    .map((entry) => `${entry.kind}:${entry.id}`)
    .join("/");
  if (fromDoc !== undefined && fromPath !== "") return `${fromDoc}/${fromPath}`;
  return fromDoc ?? fromPath;
};

const containerOf = (
  block: FolioAIBlock,
  textBoxByParaId?: ReadonlyMap<string, string>,
): string => {
  const prefix = textBoxPrefixOf(block, textBoxByParaId);
  if (block.table === undefined) {
    return prefix === "" ? "root" : prefix;
  }
  const cell = `tbl:${String(block.table.tableIndex)}:r${String(block.table.rowIndex)}:c${String(block.table.cellIndex)}`;
  return prefix === "" ? cell : `${prefix}/${cell}`;
};

const visibleLength = ({ characters }: ParagraphEntry): number =>
  characters.filter(({ deleted }) => !deleted).length;

const written = (count: number): Character[] =>
  Array.from({ length: count }, () => ({ origin: null, deleted: false }));

const snapshotOf = (
  target: ReplayTarget,
  story?: FolioEditableDocumentStoryHandle,
): FolioAIEditSnapshot => {
  if (story === undefined || story.type === "main") return target.snapshot();
  const snap = target.snapshotStory?.(story);
  if (snap === undefined || snap === null) {
    return panic("The replay target has no snapshot for story", { story });
  }
  return snap;
};

const blocksOf = (
  target: ReplayTarget,
  story?: FolioEditableDocumentStoryHandle,
): FolioAIBlock[] =>
  snapshotOf(target, story).blocks.filter((b) => b.kind !== "diagnostic");

/** Bind one operation against the input snapshot (contract section 2). */
const bindOperation = (
  operation: ModeledOperation,
  snapshot: FolioAIEditSnapshot,
): BoundOperation => {
  const snapshotBlockId = blockIdOf(operation);
  const block = snapshot.blocks.find(
    (b) => b.kind !== "diagnostic" && idKey(b.id) === idKey(snapshotBlockId),
  );
  if (block === undefined) {
    return { operation, snapshotBlockId };
  }
  if (
    operation.precondition?.blockContentHash !== undefined &&
    hashFolioAIBlockText(block.text) !== operation.precondition.blockContentHash
  ) {
    return { operation, snapshotBlockId, preSkip: "preconditionFailed" };
  }
  switch (operation.type) {
    case "replaceRange":
    case "formatRange":
    case "commentOnRange": {
      const { startOffset, endOffset } = operation.range;
      if (
        startOffset < 0 ||
        endOffset > block.text.length ||
        startOffset > endOffset
      ) {
        return { operation, snapshotBlockId, preSkip: "staleRange" };
      }
      return {
        operation,
        snapshotBlockId,
        boundRange: { start: startOffset, end: endOffset },
      };
    }
    case "replaceInBlock": {
      if (operation.find.length === 0) {
        return { operation, snapshotBlockId, preSkip: "missingFind" };
      }
      const idx = block.text.indexOf(operation.find);
      if (idx < 0) {
        return { operation, snapshotBlockId, preSkip: "missingFind" };
      }
      const lastIdx = block.text.lastIndexOf(operation.find);
      if (idx !== lastIdx) {
        return { operation, snapshotBlockId, preSkip: "ambiguousFind" };
      }
      return {
        operation,
        snapshotBlockId,
        boundRange: { start: idx, end: idx + operation.find.length },
      };
    }
    case "commentOnBlock": {
      if (operation.quote === undefined) {
        return { operation, snapshotBlockId };
      }
      const idx = block.text.indexOf(operation.quote);
      if (idx < 0) {
        return { operation, snapshotBlockId, preSkip: "missingFind" };
      }
      const lastIdx = block.text.lastIndexOf(operation.quote);
      if (idx !== lastIdx) {
        return { operation, snapshotBlockId, preSkip: "ambiguousFind" };
      }
      return {
        operation,
        snapshotBlockId,
        boundRange: { start: idx, end: idx + operation.quote.length },
      };
    }
    case "deleteNote": {
      const idx = block.text.indexOf(operation.marker);
      if (idx < 0) {
        return { operation, snapshotBlockId, preSkip: "missingFind" };
      }
      const lastIdx = block.text.lastIndexOf(operation.marker);
      if (idx !== lastIdx) {
        return { operation, snapshotBlockId, preSkip: "ambiguousFind" };
      }
      return {
        operation,
        snapshotBlockId,
        boundRange: { start: idx, end: idx + operation.marker.length },
      };
    }
    case "splitBlock": {
      if (operation.offset < 0 || operation.offset > block.text.length) {
        return { operation, snapshotBlockId, preSkip: "staleRange" };
      }
      if (operation.separator !== undefined && operation.separator.length > 0) {
        const end = operation.offset + operation.separator.length;
        if (block.text.slice(operation.offset, end) !== operation.separator) {
          return { operation, snapshotBlockId, preSkip: "staleRange" };
        }
        return {
          operation,
          snapshotBlockId,
          boundRange: { start: operation.offset, end },
          boundPoint: operation.offset,
        };
      }
      return { operation, snapshotBlockId, boundPoint: operation.offset };
    }
    default:
      return { operation, snapshotBlockId };
  }
};

/** The model of the document a replay restates against. */
class ReplayModel {
  private readonly containers = new Map<string, TrackedEntry[]>();
  private readonly byKey = new Map<string, TrackedEntry>();
  private readonly paraByLiveId = new Map<string, ParagraphEntry>();
  private readonly gone = new Map<string, Gone>();
  /**
   * By snapshot block key: the entries the sequence put right after it, an
   * insertion after it or the second half of a split of it, in the order
   * they were put in.
   */
  private readonly putAfter = new Map<string, string[]>();
  private readonly snapshotText = new Map<string, string>();
  private nextTableKey = 0;

  constructor(
    blocks: readonly FolioAIBlock[],
    textBoxByParaId?: ReadonlyMap<string, string>,
  ) {
    const root: TrackedEntry[] = [];
    this.containers.set("root", root);
    const tablesByIndex = new Map<number, TableEntry>();
    let lastOuterCellContainer: string | undefined;

    for (const block of blocks) {
      if (block.kind === "diagnostic") continue;
      const key = idKey(block.id);
      this.snapshotText.set(key, block.text);
      const container = containerOf(block, textBoxByParaId);
      const para: ParagraphEntry = {
        kind: "paragraph",
        key,
        id: block.id,
        container,
        characters: Array.from(block.text, (_, offset) => ({
          origin: { key, offset },
          deleted: false,
        })),
      };
      this.byKey.set(key, para);
      this.paraByLiveId.set(key, para);
      if (block.table === undefined) {
        lastOuterCellContainer = undefined;
        const hostList = this.containers.get(container) ?? [];
        hostList.push(para);
        this.containers.set(container, hostList);
      } else {
        const isNested =
          block.table.outerTableIndex !== undefined &&
          block.table.tableIndex !== block.table.outerTableIndex;
        let tbl = tablesByIndex.get(block.table.tableIndex);
        if (tbl === undefined) {
          const tKey = `tbl:${String(this.nextTableKey++)}`;
          const textBoxHost = textBoxPrefixOf(block, textBoxByParaId);
          const defaultHost = textBoxHost === "" ? "root" : textBoxHost;
          const hostContainer =
            isNested && lastOuterCellContainer !== undefined
              ? lastOuterCellContainer
              : defaultHost;
          tbl = {
            kind: "table",
            key: tKey,
            container: hostContainer,
            cellKeys: [],
          };
          tablesByIndex.set(block.table.tableIndex, tbl);
          this.byKey.set(tKey, tbl);
          const hostList = this.containers.get(hostContainer) ?? [];
          hostList.push(tbl);
          this.containers.set(hostContainer, hostList);
        }
        if (!isNested) lastOuterCellContainer = container;
        tbl.cellKeys.push(key);
        const cellList = this.containers.get(container) ?? [];
        cellList.push(para);
        this.containers.set(container, cellList);
      }
    }
  }

  private byId(id: string): ParagraphEntry {
    return (
      this.paraByLiveId.get(idKey(id)) ??
      panic("The replay lost a paragraph a receipt names", { id })
    );
  }

  /** The id a snapshot paragraph has now, or undefined when it is gone. */
  idOf(snapshotId: string): string | undefined {
    const entry = this.byKey.get(idKey(snapshotId));
    return entry?.kind === "paragraph" ? entry.id : undefined;
  }

  /**
   * Where a snapshot range stands now: all snapshot characters standing
   * non-deleted, contiguous, in one paragraph, with nothing inserted inside.
   */
  rangeOf(
    snapshotId: string,
    start: number,
    end: number,
  ):
    | { status: "ok"; id: string; startOffset: number; endOffset: number }
    | { status: "skipped"; reason: "missingBlock" | "removedContent" } {
    if (start === end) {
      const pt = this.pointOf(snapshotId, start);
      if (pt.status !== "ok") return pt;
      return {
        status: "ok",
        id: pt.id,
        startOffset: pt.offset,
        endOffset: pt.offset,
      };
    }
    const key = idKey(snapshotId);
    for (const para of this.paraByLiveId.values()) {
      let liveStart = -1;
      let liveEnd = -1;
      let matched = 0;
      let visIdx = 0;
      for (const ch of para.characters) {
        if (ch.deleted) continue;
        if (
          ch.origin !== null &&
          ch.origin.key === key &&
          ch.origin.offset >= start &&
          ch.origin.offset < end
        ) {
          if (liveStart < 0) liveStart = visIdx;
          if (ch.origin.offset !== start + matched) {
            return { status: "skipped", reason: "removedContent" };
          }
          matched += 1;
          liveEnd = visIdx + 1;
        } else if (liveStart >= 0 && matched < end - start) {
          return { status: "skipped", reason: "removedContent" };
        }
        visIdx += 1;
      }
      if (matched === end - start) {
        return {
          status: "ok",
          id: para.id,
          startOffset: liveStart,
          endOffset: liveEnd,
        };
      }
      if (matched > 0) {
        return { status: "skipped", reason: "removedContent" };
      }
    }
    return { status: "skipped", reason: "removedContent" };
  }

  /**
   * Where a snapshot offset stands now: a paragraph id and an offset in its
   * visible text. Characters pending a tracked deletion still stand in the
   * live view (contract 3.2), so a point anchored at one translates to its
   * live paragraph and lets the single call decide.
   */
  pointOf(
    snapshotId: string,
    offset: number,
  ):
    | { status: "ok"; id: string; offset: number }
    | { status: "skipped"; reason: "missingBlock" | "removedContent" } {
    const key = idKey(snapshotId);
    const length = this.snapshotText.get(key)?.length ?? 0;
    const [lookup, past] = offset < length ? [offset, 0] : [length - 1, 1];
    if (lookup < 0) {
      const id = this.idOf(snapshotId);
      return id === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : { status: "ok", id, offset: 0 };
    }
    for (const para of this.paraByLiveId.values()) {
      const at = para.characters.findIndex(
        ({ origin }) => origin?.key === key && origin.offset === lookup,
      );
      if (at < 0) continue;
      const before = para.characters
        .slice(0, at + past)
        .filter(({ deleted }) => !deleted).length;
      return { status: "ok", id: para.id, offset: before };
    }
    return this.byKey.has(key)
      ? { status: "skipped", reason: "removedContent" }
      : { status: "skipped", reason: GONE_REASON };
  }

  /**
   * Where a splitBlock's separator stands now. Like `pointOf`, characters
   * pending a tracked deletion still stand in the live view (contract 3.2), so
   * if every character of `[start, end)` still stands (even if pending
   * deletion) contiguous in one paragraph, the offset translates and the
   * single call decides. If any character was actually removed (direct delete,
   * replace, or split), returns `removedContent`.
   */
  splitRangeOf(
    snapshotId: string,
    start: number,
    end: number,
  ):
    | { status: "ok"; id: string; offset: number }
    | { status: "skipped"; reason: "missingBlock" | "removedContent" } {
    const key = idKey(snapshotId);
    for (const para of this.paraByLiveId.values()) {
      let liveStart = -1;
      let matched = 0;
      let visIdx = 0;
      for (const ch of para.characters) {
        if (
          ch.origin !== null &&
          ch.origin.key === key &&
          ch.origin.offset >= start &&
          ch.origin.offset < end
        ) {
          if (liveStart < 0) liveStart = visIdx;
          if (ch.origin.offset !== start + matched) {
            return { status: "skipped", reason: "removedContent" };
          }
          matched += 1;
        } else if (liveStart >= 0 && matched < end - start) {
          return { status: "skipped", reason: "removedContent" };
        }
        if (!ch.deleted) visIdx += 1;
      }
      if (matched === end - start) {
        return { status: "ok", id: para.id, offset: liveStart };
      }
      if (matched > 0) {
        return { status: "skipped", reason: "removedContent" };
      }
    }
    return { status: "skipped", reason: "removedContent" };
  }

  /** The gap an insertion beside `snapshotId` restates to (contract 3.3). */
  gapOf(
    snapshotId: string,
    side: Gap["side"],
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    const key = idKey(snapshotId);
    if (side === "before") return this.before(key);
    const put = this.putAfter.get(key) ?? [];
    let lastStanding: TrackedEntry | undefined;
    for (const candidateKey of put) {
      const entry = this.byKey.get(candidateKey);
      if (entry !== undefined) lastStanding = entry;
    }
    return this.after(lastStanding?.key ?? put.at(-1) ?? key);
  }

  private gapAddressOf(
    entry: TrackedEntry,
    side: Gap["side"],
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    if (entry.kind === "paragraph") {
      return {
        status: "ok",
        gap: { side, id: entry.id, besideTable: false },
      };
    }
    const cellKey = entry.cellKeys.at(0);
    const cell = cellKey === undefined ? undefined : this.byKey.get(cellKey);
    if (cell?.kind !== "paragraph") {
      return { status: "skipped", reason: GONE_REASON };
    }
    return { status: "ok", gap: { side, id: cell.id, besideTable: true } };
  }

  private after(
    key: string,
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.byKey.get(key);
    if (standing !== undefined) return this.gapAddressOf(standing, "after");
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "skipped", reason: GONE_REASON };
    if (gone.type === "joined") return this.after(gone.into);
    if (gone.before !== undefined) {
      const beforeEntry = this.byKey.get(gone.before);
      if (
        beforeEntry?.kind === "table" &&
        beforeEntry.container !== "root" &&
        gone.after !== undefined
      ) {
        return this.before(gone.after);
      }
      return this.after(gone.before);
    }
    const first = this.containers.get(gone.container)?.at(0);
    if (first === undefined) return { status: "skipped", reason: GONE_REASON };
    return this.gapAddressOf(first, "before");
  }

  private before(
    key: string,
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.byKey.get(key);
    if (standing !== undefined) return this.gapAddressOf(standing, "before");
    const gone = this.gone.get(key);
    if (gone === undefined) return { status: "skipped", reason: GONE_REASON };
    if (gone.type === "joined") return this.before(gone.into);
    if (gone.after !== undefined) {
      const afterEntry = this.byKey.get(gone.after);
      if (
        afterEntry?.kind === "table" &&
        afterEntry.container !== "root" &&
        gone.before !== undefined
      ) {
        return this.after(gone.before);
      }
      return this.before(gone.after);
    }
    const last = this.containers.get(gone.container)?.at(-1);
    if (last === undefined) return { status: "skipped", reason: GONE_REASON };
    return this.gapAddressOf(last, "after");
  }

  private recordPut(key: string, put: readonly string[]): void {
    const existing = this.putAfter.get(key);
    if (existing === undefined) this.putAfter.set(key, [...put]);
    else existing.push(...put);
  }

  private prependPut(key: string, put: readonly string[]): void {
    const existing = this.putAfter.get(key);
    if (existing === undefined) this.putAfter.set(key, [...put]);
    else existing.unshift(...put);
  }

  private enclosingTableOf(cellKey: string): TableEntry | undefined {
    for (const entry of this.byKey.values()) {
      if (entry.kind === "table" && entry.cellKeys.includes(cellKey)) {
        return entry;
      }
    }
    return undefined;
  }

  private removeEntry(entry: TrackedEntry): void {
    const list = this.containers.get(entry.container);
    if (list === undefined) return;
    const at = list.indexOf(entry);
    if (at < 0) return;
    this.gone.set(entry.key, {
      type: "deleted",
      container: entry.container,
      before: list[at - 1]?.key,
      after: list[at + 1]?.key,
    });
    list.splice(at, 1);
    this.byKey.delete(entry.key);
    if (entry.kind === "paragraph") {
      this.paraByLiveId.delete(idKey(entry.id));
    }
  }

  private joinParagraph(
    retired: ParagraphEntry,
    survivor: ParagraphEntry,
  ): void {
    const list = this.containers.get(retired.container);
    if (list !== undefined) {
      const at = list.indexOf(retired);
      if (at >= 0) list.splice(at, 1);
    }
    this.gone.set(retired.key, { type: "joined", into: survivor.key });
    this.byKey.delete(retired.key);
    this.paraByLiveId.delete(idKey(retired.id));
  }

  /** Follow what one applied call did, read from its receipt and the document after it. */
  record({
    bound,
    sent,
    mode,
    identity,
    blockIds,
    after,
    strictReceipts,
  }: {
    bound: BoundOperation;
    sent: ModeledOperation;
    mode: FolioDocumentOperationMode;
    identity: ParagraphIdentity | undefined;
    blockIds: readonly string[] | undefined;
    after: readonly FolioAIBlock[];
    strictReceipts: boolean;
  }): void {
    const afterById = new Map(
      after.filter((b) => b.kind !== "diagnostic").map((b) => [idKey(b.id), b]),
    );
    const put = after
      .filter(
        (b) => b.kind !== "diagnostic" && !this.paraByLiveId.has(idKey(b.id)),
      )
      .map((b) => b.id);
    if (strictReceipts) {
      const expected = put.map(idKey);
      if (
        blockIds === undefined
          ? put.length !== 0
          : blockIds.length === 0 ||
            blockIds.length !== put.length ||
            blockIds.some((id, index) => idKey(id) !== expected[index])
      ) {
        return panic(
          "A receipt's blockIds differ from the paragraphs its call put in",
          { put, blockIds },
        );
      }
    }
    const textOf = (id: string): string =>
      afterById.get(idKey(id))?.text ??
      panic("The document lost a paragraph the replay expects", { id });
    const tracked = mode !== "direct";

    switch (sent.type) {
      case "mergeBlockWithNext": {
        const first = this.byId(sent.blockId);
        const list = this.containers.get(first.container);
        const nextEntry = list?.[list.indexOf(first) + 1];
        if (identity === undefined) {
          first.characters.push(
            ...written(
              Math.max(0, textOf(first.id).length - visibleLength(first)),
            ),
          );
          break;
        }
        if (identity.type !== "joined") {
          return panic("A merge reported no join", { identity });
        }
        const survivor = this.byId(identity.blockId);
        const retired = this.byId(identity.retiredBlockId);
        const second = nextEntry?.kind === "paragraph" ? nextEntry : survivor;
        const separator = Math.max(
          0,
          textOf(survivor.id).length -
            visibleLength(first) -
            visibleLength(second),
        );
        survivor.characters = [
          ...first.characters,
          ...written(separator),
          ...second.characters,
        ];
        this.joinParagraph(retired, survivor);
        break;
      }
      case "deleteBlock": {
        const deleted = this.byId(sent.blockId);
        const remains = afterById.has(idKey(deleted.id));
        const keep = () => {
          if (!remains) this.removeEntry(deleted);
          else if (!tracked) deleted.characters = [];
          else {
            for (const ch of deleted.characters) ch.deleted = true;
          }
        };
        if (
          identity?.type === "deletedFinalHoldsPrevious" &&
          !afterById.has(idKey(identity.retiredBlockId))
        ) {
          const previous = this.byId(identity.retiredBlockId);
          this.removeEntry(deleted);
          this.paraByLiveId.delete(idKey(previous.id));
          previous.id = identity.blockId;
          this.paraByLiveId.set(idKey(previous.id), previous);
          break;
        }
        if (identity?.type === "joined") {
          if (idKey(identity.retiredBlockId) === idKey(deleted.id)) {
            this.removeEntry(deleted);
            break;
          }
          const retired = this.byId(identity.retiredBlockId);
          const survivor = this.byId(identity.blockId);
          survivor.characters = [...retired.characters, ...survivor.characters];
          this.joinParagraph(retired, survivor);
          keep();
          break;
        }
        keep();
        break;
      }
      case "splitBlock": {
        const split = this.byId(sent.blockId);
        const newBlock = after.find(
          (b) => b.kind !== "diagnostic" && !this.paraByLiveId.has(idKey(b.id)),
        );
        if (newBlock === undefined) {
          return panic("A split put in no paragraph", { put });
        }
        const sepLen = sent.separator?.length ?? 0;
        let vis = 0;
        let cut = split.characters.length;
        let cutEnd = split.characters.length;
        for (let i = 0; i < split.characters.length; i += 1) {
          if (!split.characters[i]!.deleted) {
            if (vis === sent.offset) {
              cut = i;
              if (sepLen === 0) {
                cutEnd = i;
                break;
              }
            }
            if (sepLen > 0 && vis === sent.offset + sepLen) {
              cutEnd = i;
              break;
            }
            vis += 1;
          }
        }
        if (sepLen === 0 && cut === split.characters.length) cutEnd = cut;
        const created: ParagraphEntry = {
          kind: "paragraph",
          key: idKey(newBlock.id),
          id: newBlock.id,
          container: split.container,
          characters: split.characters.slice(cutEnd),
        };
        if (tracked && cutEnd > cut) {
          const kept = split.characters.slice(0, cutEnd);
          for (let i = cut; i < cutEnd; i += 1) {
            kept[i] = { ...kept[i]!, deleted: true };
          }
          split.characters = kept;
        } else {
          split.characters = split.characters.slice(0, cut);
        }
        const list = this.containers.get(split.container);
        if (list !== undefined) {
          list.splice(list.indexOf(split) + 1, 0, created);
        }
        this.byKey.set(created.key, created);
        this.paraByLiveId.set(created.key, created);
        this.prependPut(split.key, [created.key]);
        break;
      }
      case "insertBeforeBlock":
      case "insertAfterBlock":
      case "insertTable":
      case "insertSignatureTable": {
        const newBlocks = after.filter(
          (b) => b.kind !== "diagnostic" && !this.paraByLiveId.has(idKey(b.id)),
        );
        if (newBlocks.length === 0) break;
        const anchorPara = this.paraByLiveId.get(idKey(sent.blockId));
        const isTableInsert =
          sent.type === "insertTable" || sent.type === "insertSignatureTable";
        const besideTable =
          isTableInsert ||
          ((sent.type === "insertBeforeBlock" ||
            sent.type === "insertAfterBlock") &&
            sent.tablePlacement === "besideTable");
        const anchorIsInCell =
          anchorPara !== undefined && anchorPara.container.includes("tbl:");
        const anchorContainer =
          besideTable && anchorIsInCell
            ? (this.enclosingTableOf(anchorPara.key)?.container ?? "root")
            : (anchorPara?.container ?? "root");
        const list = this.containers.get(anchorContainer);
        const isAfter =
          sent.type === "insertAfterBlock" ||
          (isTableInsert && sent.position !== "before");
        const tableBlocks = isTableInsert
          ? newBlocks.filter((b) => b.table !== undefined)
          : [];
        const plainBlocks = isTableInsert
          ? newBlocks.filter((b) => b.table === undefined)
          : newBlocks;
        const insertedEntries: TrackedEntry[] = [];
        const addedKeys: string[] = [];

        if (tableBlocks.length > 0) {
          const tKey = `tbl:${String(this.nextTableKey++)}`;
          const cellKeys: string[] = [];
          for (const cb of tableBlocks) {
            const cKey = idKey(cb.id);
            const cContainer = containerOf(cb);
            const cPara: ParagraphEntry = {
              kind: "paragraph",
              key: cKey,
              id: cb.id,
              container: cContainer,
              characters: written(cb.text.length),
            };
            cellKeys.push(cKey);
            this.byKey.set(cKey, cPara);
            this.paraByLiveId.set(cKey, cPara);
            const cellList = this.containers.get(cContainer) ?? [];
            cellList.push(cPara);
            this.containers.set(cContainer, cellList);
          }
          const tbl: TableEntry = {
            kind: "table",
            key: tKey,
            container: anchorContainer,
            cellKeys,
          };
          this.byKey.set(tKey, tbl);
          insertedEntries.push(tbl);
          addedKeys.push(tKey);
        }

        const anchorAfterIdx =
          anchorPara === undefined
            ? -1
            : after.findIndex(
                (b) =>
                  b.kind !== "diagnostic" &&
                  idKey(b.id) === idKey(anchorPara.id),
              );
        for (const pb of plainBlocks) {
          const pKey = idKey(pb.id);
          const pPara: ParagraphEntry = {
            kind: "paragraph",
            key: pKey,
            id: pb.id,
            container: anchorContainer,
            characters: written(pb.text.length),
          };
          this.byKey.set(pKey, pPara);
          this.paraByLiveId.set(pKey, pPara);
          insertedEntries.push(pPara);
          const pbAfterIdx = after.findIndex(
            (b) => b.kind !== "diagnostic" && idKey(b.id) === pKey,
          );
          const isFinalRotationBeforeAnchor =
            sent.type === "insertAfterBlock" &&
            anchorAfterIdx >= 0 &&
            pbAfterIdx >= 0 &&
            pbAfterIdx < anchorAfterIdx;
          if (tableBlocks.length === 0 && !isFinalRotationBeforeAnchor) {
            addedKeys.push(pKey);
          }
        }

        if (list !== undefined && insertedEntries.length > 0) {
          const afterOrder = new Map(
            after
              .filter((b) => b.kind !== "diagnostic")
              .map((b, i) => [idKey(b.id), i]),
          );
          const firstInsertedBlock = tableBlocks.at(0) ?? plainBlocks.at(0);
          const firstInsertedPos =
            firstInsertedBlock === undefined
              ? undefined
              : afterOrder.get(idKey(firstInsertedBlock.id));
          if (firstInsertedPos !== undefined) {
            const insertAt = list.findIndex((entry) => {
              const repKey =
                entry.kind === "paragraph"
                  ? idKey(entry.id)
                  : entry.cellKeys.at(0);
              const repPos =
                repKey === undefined ? undefined : afterOrder.get(repKey);
              return repPos !== undefined && repPos > firstInsertedPos;
            });
            list.splice(
              insertAt < 0 ? list.length : insertAt,
              0,
              ...insertedEntries,
            );
          } else if (anchorPara !== undefined) {
            const idx = list.indexOf(anchorPara);
            if (idx < 0 && anchorPara.container !== anchorContainer) {
              const tblIdx = list.findIndex(
                (e) =>
                  e.kind === "table" && e.cellKeys.includes(anchorPara.key),
              );
              if (tblIdx >= 0) {
                list.splice(
                  isAfter ? tblIdx + 1 : tblIdx,
                  0,
                  ...insertedEntries,
                );
              }
            } else if (idx >= 0) {
              list.splice(isAfter ? idx + 1 : idx, 0, ...insertedEntries);
            }
          }
        }

        if (
          bound.operation.type === "insertAfterBlock" ||
          ((bound.operation.type === "insertTable" ||
            bound.operation.type === "insertSignatureTable") &&
            bound.operation.position !== "before")
        ) {
          if (addedKeys.length > 0) {
            this.recordPut(idKey(bound.snapshotBlockId), addedKeys);
          }
        }
        break;
      }
      case "replaceBlock": {
        const replaced = this.byId(sent.blockId);
        const kept = tracked
          ? replaced.characters.map(({ origin }) => ({ origin, deleted: true }))
          : [];
        replaced.characters = [...kept, ...written(textOf(replaced.id).length)];
        break;
      }
      case "replaceRange": {
        const target = this.byId(sent.range.blockId);
        const { startOffset, endOffset } = sent.range;
        let vis = 0;
        let startIdx = target.characters.length;
        let endIdx = target.characters.length;
        for (let i = 0; i < target.characters.length; i += 1) {
          if (!target.characters[i]!.deleted) {
            if (vis === startOffset) startIdx = i;
            vis += 1;
            if (vis === endOffset) {
              endIdx = i + 1;
              break;
            }
          }
        }
        if (startOffset === endOffset) endIdx = startIdx;
        if (tracked) {
          for (let i = startIdx; i < endIdx; i += 1) {
            target.characters[i]!.deleted = true;
          }
          target.characters.splice(endIdx, 0, ...written(sent.replace.length));
        } else {
          target.characters.splice(
            startIdx,
            endIdx - startIdx,
            ...written(sent.replace.length),
          );
        }
        break;
      }
      case "replaceInBlock":
      case "deleteNote": {
        const target = this.byId(sent.blockId);
        const afterBlock = afterById.get(idKey(sent.blockId));
        if (
          afterBlock !== undefined &&
          visibleLength(target) !== afterBlock.text.length
        ) {
          target.characters = written(afterBlock.text.length);
        }
        break;
      }
      case "formatRange":
      case "commentOnRange":
      case "setBlockParagraphProperties":
      case "commentOnBlock":
        break;
      default:
        sent satisfies never;
    }

    // Reconcile any paragraphs removed by a tracked same-author retraction.
    for (const para of [...this.paraByLiveId.values()]) {
      if (!afterById.has(idKey(para.id))) {
        this.removeEntry(para);
      }
    }

    if (strictReceipts) {
      this.agreeWith(after);
    }
  }

  /**
   * The model must read as the document does: the same paragraphs, and each
   * snapshot character where the model says it is.
   */
  private agreeWith(after: readonly FolioAIBlock[]): void {
    const order = after.map(({ id }) => idKey(id));
    const ids = [...this.paraByLiveId.values()].map(({ id }) => idKey(id));
    if (order.length !== ids.length || ids.some((id) => !order.includes(id))) {
      panic("The replay's paragraphs differ from the document's", {
        order,
        ids,
      });
    }
    const root = this.containers.get("root");
    if (root !== undefined && root.every((e) => e.kind === "paragraph")) {
      root.sort(
        (left, right) =>
          order.indexOf(idKey((left as ParagraphEntry).id)) -
          order.indexOf(idKey((right as ParagraphEntry).id)),
      );
    }
    for (const block of after) {
      const paragraph = this.byId(block.id);
      const visible = paragraph.characters.filter(({ deleted }) => !deleted);
      const misread =
        visible.length !== block.text.length ||
        visible.some(
          ({ origin }, offset) =>
            origin !== null &&
            this.snapshotText.get(origin.key)?.[origin.offset] !==
              block.text[offset],
        );
      if (misread) {
        panic("The replay's words differ from the document's", {
          id: block.id,
          text: block.text,
        });
      }
    }
  }
}

const stripPrecondition = <T extends ModeledOperation>(operation: T): T => {
  if (operation.precondition === undefined) return operation;
  const copy = { ...operation };
  delete copy.precondition;
  return copy;
};

/** `bound` restated against the model, or a typed skip when what it names is gone. */
const restate = (
  bound: BoundOperation,
  model: ReplayModel,
  liveSnapshot: FolioAIEditSnapshot,
):
  | { status: "ok"; operation: ModeledOperation }
  | { status: "skipped"; reason: string } => {
  if (bound.preSkip !== undefined) {
    return { status: "skipped", reason: bound.preSkip };
  }
  const operation = stripPrecondition(bound.operation);
  const { snapshotBlockId } = bound;
  switch (operation.type) {
    case "replaceBlock":
    case "deleteBlock":
    case "mergeBlockWithNext":
    case "setBlockParagraphProperties": {
      const blockId = model.idOf(snapshotBlockId);
      return blockId === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : { status: "ok", operation: { ...operation, blockId } };
    }
    case "commentOnBlock": {
      if (operation.quote === undefined || bound.boundRange === undefined) {
        const blockId = model.idOf(snapshotBlockId);
        return blockId === undefined
          ? { status: "skipped", reason: GONE_REASON }
          : { status: "ok", operation: { ...operation, blockId } };
      }
      const moved = model.rangeOf(
        snapshotBlockId,
        bound.boundRange.start,
        bound.boundRange.end,
      );
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.id),
      );
      if (liveBlock === undefined) {
        return { status: "skipped", reason: "removedContent" };
      }
      return {
        status: "ok",
        operation: {
          id: operation.id,
          type: "commentOnRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: moved.id,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
          comment: operation.comment,
        },
      };
    }
    case "replaceInBlock": {
      if (bound.boundRange === undefined) {
        const blockId = model.idOf(snapshotBlockId);
        return blockId === undefined
          ? { status: "skipped", reason: GONE_REASON }
          : { status: "ok", operation: { ...operation, blockId } };
      }
      const moved = model.rangeOf(
        snapshotBlockId,
        bound.boundRange.start,
        bound.boundRange.end,
      );
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.id),
      );
      if (liveBlock === undefined) {
        return { status: "skipped", reason: "removedContent" };
      }
      return {
        status: "ok",
        operation: {
          id: operation.id,
          type: "replaceRange",
          range: {
            type: "textRange",
            story: "main",
            blockId: moved.id,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
          replace: operation.replace,
          ...(operation.comment === undefined
            ? {}
            : { comment: operation.comment }),
        },
      };
    }
    case "replaceRange":
    case "formatRange":
    case "commentOnRange": {
      const { start, end } = bound.boundRange ?? {
        start: operation.range.startOffset,
        end: operation.range.endOffset,
      };
      const moved = model.rangeOf(snapshotBlockId, start, end);
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.id),
      );
      if (liveBlock === undefined) {
        return { status: "skipped", reason: "removedContent" };
      }
      return {
        status: "ok",
        operation: {
          ...operation,
          range: {
            ...operation.range,
            blockId: moved.id,
            startOffset: moved.startOffset,
            endOffset: moved.endOffset,
            selectedTextHash: hashFolioAIBlockText(
              liveBlock.text.slice(moved.startOffset, moved.endOffset),
            ),
          },
        },
      };
    }
    case "deleteNote": {
      if (bound.boundRange === undefined) {
        const blockId = model.idOf(snapshotBlockId);
        return blockId === undefined
          ? { status: "skipped", reason: GONE_REASON }
          : { status: "ok", operation: { ...operation, blockId } };
      }
      const moved = model.rangeOf(
        snapshotBlockId,
        bound.boundRange.start,
        bound.boundRange.end,
      );
      if (moved.status !== "ok") return moved;
      const liveBlock = liveSnapshot.blocks.find(
        (b) => idKey(b.id) === idKey(moved.id),
      );
      if (liveBlock === undefined) {
        return { status: "skipped", reason: "removedContent" };
      }
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.id,
          marker: liveBlock.text.slice(moved.startOffset, moved.endOffset),
        },
      };
    }
    case "splitBlock": {
      if (bound.boundRange !== undefined) {
        const moved = model.splitRangeOf(
          snapshotBlockId,
          bound.boundRange.start,
          bound.boundRange.end,
        );
        if (moved.status !== "ok") return moved;
        return {
          status: "ok",
          operation: {
            ...operation,
            blockId: moved.id,
            offset: moved.offset,
          },
        };
      }
      const moved = model.pointOf(
        snapshotBlockId,
        bound.boundPoint ?? operation.offset,
      );
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.id,
          offset: moved.offset,
        },
      };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock": {
      const moved = model.gapOf(
        snapshotBlockId,
        operation.type === "insertAfterBlock" ? "after" : "before",
      );
      if (moved.status !== "ok") return moved;
      const { gap } = moved;
      return {
        status: "ok",
        operation:
          gap.side === "after"
            ? {
                ...operation,
                type: "insertAfterBlock",
                blockId: gap.id,
                ...(gap.besideTable
                  ? { tablePlacement: "besideTable" as const }
                  : {}),
              }
            : {
                ...operation,
                type: "insertBeforeBlock",
                blockId: gap.id,
                ...(gap.besideTable
                  ? { tablePlacement: "besideTable" as const }
                  : {}),
              },
      };
    }
    case "insertTable":
    case "insertSignatureTable": {
      const moved = model.gapOf(
        snapshotBlockId,
        operation.position === "before" ? "before" : "after",
      );
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          position: moved.gap.side,
          blockId: moved.gap.id,
        },
      };
    }
    default:
      operation satisfies never;
      return panic("Unknown modeled operation");
  }
};

export type ReplayOptions<Reading> = {
  target: ReplayTarget;
  operations: readonly FolioDocumentOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  atomic?: boolean;
  stampForIndex?: (index: number) => RevisionStamp;
  /** What to read of the document after each listed operation. */
  read: (target: ReplayTarget) => Reading;
};

/** Each listed operation's outcome, and the document read after each. */
export type ListedReplay<Reading> = {
  outcomes: ReplayOutcome[];
  readings: Reading[];
};

const applySingleCall = (
  target: ReplayTarget,
  options: {
    mode: FolioDocumentOperationMode;
    operation: ModeledOperation;
    story?: FolioEditableDocumentStoryHandle;
    revisionStamp?: RevisionStamp;
  },
): FolioDocumentOperationResult => {
  const snapshot = snapshotOf(target, options.story);
  const batch: FolioDocumentOperationBatchInput = {
    version: FOLIO_DOCUMENT_OPERATION_CONTRACT_VERSION,
    mode: options.mode,
    operations: [options.operation],
  };
  const stamp =
    options.revisionStamp === undefined
      ? {}
      : { revisionStamp: options.revisionStamp };
  if (options.story === undefined || options.story.type === "main") {
    return target.applyDocumentOperations(batch, {
      snapshot,
      undefinedReferences: "refuse",
      ...stamp,
    });
  }
  if (target.applyDocumentOperationsToStory === undefined) {
    return panic("The replay target does not support story operations", {
      story: options.story,
    });
  }
  return target.applyDocumentOperationsToStory({
    story: options.story,
    batch,
    snapshot,
    undefinedReferences: "refuse",
    ...stamp,
  });
};

/**
 * `operations`, read at `target`'s document, sent to it one at a time in
 * listed order, each restated against what the ones before it left.
 */
export const replayInListedOrder = <Reading>({
  target,
  operations,
  mode,
  story,
  atomic = false,
  stampForIndex,
  read,
}: ReplayOptions<Reading>): ListedReplay<Reading> => {
  const initialSnapshot = snapshotOf(target, story);
  const initialBlocks = initialSnapshot.blocks.filter(
    (b) => b.kind !== "diagnostic",
  );
  const hasTables = initialBlocks.some((b) => b.table !== undefined);
  const strictReceipts =
    (story === undefined || story.type === "main") &&
    !hasTables &&
    operations.every(
      (op) =>
        op.type !== "insertTable" &&
        op.type !== "insertSignatureTable" &&
        op.type !== "replaceRange" &&
        op.type !== "formatRange" &&
        op.type !== "commentOnRange" &&
        op.type !== "replaceInBlock" &&
        op.type !== "deleteNote",
    );
  const textBoxByParaId =
    target.toDocument === undefined
      ? undefined
      : collectTextBoxContainers(target.toDocument().package);
  const model = new ReplayModel(initialBlocks, textBoxByParaId);
  const boundOperations = operations.map((operation) => {
    if (!isModeled(operation)) {
      return panic("The replay does not model this operation", {
        type: operation.type,
      });
    }
    return bindOperation(operation, initialSnapshot);
  });

  const outcomes: ReplayOutcome[] = [];
  const readings: Reading[] = [];

  for (const [index, bound] of boundOperations.entries()) {
    const liveSnap = snapshotOf(target, story);
    const restated = restate(bound, model, liveSnap);
    if (restated.status === "skipped") {
      outcomes.push({
        id: bound.operation.id,
        status: "skipped",
        reason: restated.reason,
      });
      readings.push(read(target));
      if (atomic) break;
      continue;
    }
    const result = applySingleCall(target, {
      mode,
      operation: restated.operation,
      ...(story === undefined ? {} : { story }),
      ...(stampForIndex === undefined
        ? {}
        : { revisionStamp: stampForIndex(index) }),
    });
    const applied = result.applied.at(0);
    const skipped = result.skipped.at(0);
    if (applied !== undefined) {
      model.record({
        bound,
        sent: restated.operation,
        mode,
        identity: applied.paragraphIdentity,
        blockIds: applied.blockIds,
        after: blocksOf(target, story),
        strictReceipts,
      });
      outcomes.push({
        id: bound.operation.id,
        status: "applied",
        ...(applied.paragraphIdentity === undefined
          ? {}
          : { paragraphIdentity: applied.paragraphIdentity }),
        ...(applied.revisionIds === undefined
          ? {}
          : { revisionIds: applied.revisionIds }),
        ...(applied.suggestionId === undefined
          ? {}
          : { suggestionId: applied.suggestionId }),
      });
    } else if (skipped !== undefined) {
      outcomes.push({
        id: bound.operation.id,
        status: "skipped",
        reason: skipped.reason,
      });
      readings.push(read(target));
      if (atomic) break;
      continue;
    } else {
      panic("A single call neither applied nor skipped its operation");
    }
    readings.push(read(target));
  }
  return { outcomes, readings };
};
