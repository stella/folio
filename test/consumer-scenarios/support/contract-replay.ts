/**
 * The batch rules (`docs/document-operation-batches.md`) as single calls. Every operation of a listed sequence is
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

/** An operation as a caller lists it, a table written as text included. */
export type ListedOperation =
  FolioDocumentOperationBatchInput["operations"][number];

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

type TableColumnEntry = {
  key: string;
  tableKey: string;
};

type GoneTableColumn = {
  tableKey: string;
  before: string | undefined;
  after: string | undefined;
};

type TableCellEntry = {
  key: string;
  tableKey: string;
  rowKey: string;
  container: string;
  colStartKey: string;
  colEndKey: string;
};

type TableRowEntry = {
  key: string;
  tableKey: string;
  cells: TableCellEntry[];
};

type GoneTableRow = {
  tableKey: string;
  before: string | undefined;
  after: string | undefined;
};

type TableEntry = {
  kind: "table";
  key: string;
  container: string;
  cellKeys: string[];
  rows: TableRowEntry[];
  columns: TableColumnEntry[];
};

type TableBinding = {
  tableKey: string;
  rowKey: string;
  colStartKey: string;
  colEndKey: string;
  cellKey: string;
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
      /** The neighbours a content control held apart from it. */
      heldApart: readonly string[];
      /** It stood in a content control, so its neighbours do too. */
      inControl: boolean;
    }
  | { type: "joined"; into: string };

type Gap = {
  side: "before" | "after";
  id: string;
  besideTable: boolean;
};

type BoundOperation = {
  operation: ListedOperation;
  snapshotBlockId: string;
  boundRange?: { start: number; end: number };
  boundPoint?: number;
  tableBinding?: TableBinding;
  endTableBinding?: TableBinding;
  /** The table a block goes beside, named through a paragraph in it. */
  besideTableKey?: string;
  preSkip?: string;
};

const blockIdOf = (operation: ListedOperation): string => {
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

/** The innermost content control that holds each paragraph, by paragraph. */
const collectContentControls = (doc: unknown): Map<string, string> => {
  const byParaId = new Map<string, string>();
  let nextControl = 0;
  const walk = (node: unknown, control: string | undefined): void => {
    if (node === null || typeof node !== "object") return;
    if (node instanceof Map || Array.isArray(node)) {
      for (const item of node.values()) walk(item, control);
      return;
    }
    const type = "type" in node ? node.type : undefined;
    let within = control;
    if (type === "blockSdt" || type === "blockCustomXml") {
      within = `control:${String(nextControl)}`;
      nextControl += 1;
    }
    if (
      within !== undefined &&
      type === "paragraph" &&
      "paraId" in node &&
      typeof node.paraId === "string"
    )
      byParaId.set(idKey(node.paraId), within);
    for (const [key, value] of Object.entries(node))
      if (key !== "originalBuffer" && key !== "readerCaptures")
        walk(value, within);
  };
  walk(doc, undefined);
  return byParaId;
};

/** The paragraphs of each table a comment starts right before. */
const collectCommentedTables = (doc: unknown): Set<string> => {
  const inside = new Set<string>();
  const walk = (node: unknown, commented: boolean): void => {
    if (node === null || typeof node !== "object") return;
    if (node instanceof Map) {
      for (const item of node.values()) walk(item, commented);
      return;
    }
    if (Array.isArray(node)) {
      let opened = false;
      for (const item of node) {
        const type: unknown =
          typeof item === "object" && item !== null && "type" in item
            ? item.type
            : undefined;
        if (type === "commentRangeStart") opened = true;
        else if (type !== "commentRangeEnd") {
          walk(item, commented || (opened && type === "table"));
          opened = false;
        }
      }
      return;
    }
    if (commented && "paraId" in node && typeof node.paraId === "string")
      inside.add(idKey(node.paraId));
    for (const [key, value] of Object.entries(node))
      if (key !== "originalBuffer" && key !== "readerCaptures")
        walk(value, commented);
  };
  walk(doc, false);
  return inside;
};

/** The words a paragraph holds under a pending deletion, as the document records them. */
const struckTextOf = (doc: unknown, blockId: string): string => {
  let struck = "";
  const read = (node: unknown, pending: boolean): void => {
    if (node === null || typeof node !== "object") return;
    if (Array.isArray(node)) {
      for (const item of node) read(item, pending);
      return;
    }
    const type = "type" in node ? node.type : undefined;
    if (type === "paragraph") return;
    if (type === "text" && "text" in node && typeof node.text === "string") {
      if (pending) struck += node.text;
      return;
    }
    const within = pending || type === "deletion" || type === "moveFrom";
    for (const value of Object.values(node)) read(value, within);
  };
  const find = (node: unknown): void => {
    if (node === null || typeof node !== "object") return;
    if (node instanceof Map || Array.isArray(node)) {
      for (const item of node.values()) find(item);
      return;
    }
    if (
      "type" in node &&
      node.type === "paragraph" &&
      "paraId" in node &&
      typeof node.paraId === "string" &&
      idKey(node.paraId) === idKey(blockId) &&
      "content" in node
    ) {
      read(node.content, false);
      return;
    }
    for (const [key, value] of Object.entries(node))
      if (key !== "originalBuffer" && key !== "readerCaptures") find(value);
  };
  find(doc);
  return struck;
};

/** Which of `words` stand in `text`, by their longest common subsequence. */
const standingIn = (words: readonly string[], text: string): Set<number> => {
  const best = Array.from({ length: words.length + 1 }, () =>
    Array.from({ length: text.length + 1 }, () => 0),
  );
  for (let i = words.length - 1; i >= 0; i -= 1)
    for (let j = text.length - 1; j >= 0; j -= 1)
      best[i]![j] =
        words[i] === text[j]
          ? best[i + 1]![j + 1]! + 1
          : Math.max(best[i + 1]![j]!, best[i]![j + 1]!);
  const standing = new Set<number>();
  let i = 0;
  let j = 0;
  while (i < words.length && j < text.length) {
    if (words[i] === text[j]) {
      standing.add(i);
      i += 1;
      j += 1;
    } else if (best[i + 1]![j]! >= best[i]![j + 1]!) i += 1;
    else j += 1;
  }
  return standing;
};

/** The paragraph whose words a tracked call strikes or takes back. */
const struckBlockOf = (sent: ListedOperation): string | undefined => {
  if (sent.type === "replaceRange") return sent.range.blockId;
  return sent.type === "replaceBlock" || sent.type === "deleteBlock"
    ? sent.blockId
    : undefined;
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

/** Whether a cell holds `entry`: a call names only the table around a nested one. */
const standsInCell = ({ container }: { container: string }): boolean =>
  container.includes("tbl:");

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

/** Bind one operation against the input snapshot (batch rule "Binding"). */
const bindOperation = (
  operation: ListedOperation,
  snapshot: FolioAIEditSnapshot,
  model: ReplayModel,
): BoundOperation => {
  const snapshotBlockId = blockIdOf(operation);
  const block = snapshot.blocks.find(
    (b) => b.kind !== "diagnostic" && idKey(b.id) === idKey(snapshotBlockId),
  );
  if (block === undefined) {
    return { operation, snapshotBlockId, preSkip: "missingBlock" };
  }
  if (
    operation.precondition !== undefined &&
    snapshot.anchors[block.id]?.contentHash !==
      operation.precondition.blockContentHash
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
        startOffset > endOffset ||
        hashFolioAIBlockText(block.text.slice(startOffset, endOffset)) !==
          operation.range.selectedTextHash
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
    case "deleteTable":
    case "insertTableRow":
    case "deleteTableRow":
    case "insertTableColumn":
    case "deleteTableColumn":
    case "splitTableCell": {
      const tableBinding = model.tableBindingOf(snapshotBlockId);
      if (tableBinding === undefined) {
        return { operation, snapshotBlockId, preSkip: "unsupportedBlock" };
      }
      return { operation, snapshotBlockId, tableBinding };
    }
    case "mergeTableCells": {
      const tableBinding = model.tableBindingOf(snapshotBlockId);
      if (tableBinding === undefined) {
        return { operation, snapshotBlockId, preSkip: "unsupportedBlock" };
      }
      if (operation.rowCount === undefined) {
        const endBlock = snapshot.blocks.find(
          (b) =>
            b.kind !== "diagnostic" &&
            idKey(b.id) === idKey(operation.endBlockId),
        );
        if (endBlock === undefined) {
          return { operation, snapshotBlockId, preSkip: "missingBlock" };
        }
        const endTableBinding = model.tableBindingOf(operation.endBlockId);
        if (
          endTableBinding === undefined ||
          endTableBinding.tableKey !== tableBinding.tableKey
        ) {
          return { operation, snapshotBlockId, preSkip: "unsupportedBlock" };
        }
        return { operation, snapshotBlockId, tableBinding, endTableBinding };
      }
      return { operation, snapshotBlockId, tableBinding };
    }
    case "insertBeforeBlock":
    case "insertAfterBlock":
    case "insertTable":
    case "insertSignatureTable": {
      const besideTable =
        operation.type === "insertTable" ||
        operation.type === "insertSignatureTable" ||
        operation.tablePlacement === "besideTable";
      const besideTableKey = besideTable
        ? model.outermostTableKeyOf(snapshotBlockId)
        : undefined;
      return {
        operation,
        snapshotBlockId,
        ...(besideTableKey === undefined ? {} : { besideTableKey }),
      };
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
  private readonly tableByKey = new Map<string, TableEntry>();
  private readonly rowByKey = new Map<string, TableRowEntry>();
  private readonly goneRow = new Map<string, GoneTableRow>();
  private readonly putAfterRow = new Map<string, string[]>();
  private readonly colByKey = new Map<string, TableColumnEntry>();
  private readonly goneCol = new Map<string, GoneTableColumn>();
  private readonly putAfterCol = new Map<string, string[]>();
  private readonly cellByKey = new Map<string, TableCellEntry>();
  private readonly cellByContainer = new Map<string, TableCellEntry>();
  private readonly snapshotText = new Map<string, string>();
  private nextTableKey = 0;
  private nextRowKey = 0;
  private nextColKey = 0;
  private nextCellKey = 0;

  /** The innermost content control that holds each paragraph now. */
  private controls: ReadonlyMap<string, string> = new Map();
  private commentedTables: ReadonlySet<string> = new Set();

  constructor(
    blocks: readonly FolioAIBlock[],
    textBoxByParaId?: ReadonlyMap<string, string>,
  ) {
    const root: TrackedEntry[] = [];
    this.containers.set("root", root);
    const tablesByIndex = new Map<number, TableEntry>();
    const tableBlocksByIndex = new Map<number, FolioAIBlock[]>();
    // A cell ends with a paragraph of its own, so the table's next paragraph
    // after a nested table names the cell that holds it.
    const cellAround = (at: number, outerTableIndex: number) => {
      const next = blocks
        .slice(at)
        .find(({ table }) => table?.tableIndex === outerTableIndex);
      return next === undefined
        ? undefined
        : containerOf(next, textBoxByParaId);
    };

    for (const [at, block] of blocks.entries()) {
      if (block.kind === "diagnostic") continue;
      const key = idKey(block.id);
      this.snapshotText.set(key, block.text);
      const container = containerOf(block, textBoxByParaId);
      const para: ParagraphEntry = {
        kind: "paragraph",
        key,
        id: block.id,
        container,
        characters: Array.from({ length: block.text.length }, (_, offset) => ({
          origin: { key, offset },
          deleted: false,
        })),
      };
      this.byKey.set(key, para);
      this.paraByLiveId.set(key, para);
      if (block.table === undefined) {
        const hostList = this.containers.get(container) ?? [];
        hostList.push(para);
        this.containers.set(container, hostList);
      } else {
        const { outerTableIndex, tableIndex } = block.table;
        let tbl = tablesByIndex.get(block.table.tableIndex);
        if (tbl === undefined) {
          const tKey = `tbl:${String(this.nextTableKey++)}`;
          const textBoxHost = textBoxPrefixOf(block, textBoxByParaId);
          const defaultHost = textBoxHost === "" ? "root" : textBoxHost;
          const hostContainer =
            outerTableIndex === undefined || outerTableIndex === tableIndex
              ? defaultHost
              : (cellAround(at, outerTableIndex) ?? defaultHost);
          tbl = {
            kind: "table",
            key: tKey,
            container: hostContainer,
            cellKeys: [],
            rows: [],
            columns: [],
          };
          tablesByIndex.set(block.table.tableIndex, tbl);
          tableBlocksByIndex.set(block.table.tableIndex, []);
          this.byKey.set(tKey, tbl);
          this.tableByKey.set(tKey, tbl);
          const hostList = this.containers.get(hostContainer) ?? [];
          hostList.push(tbl);
          this.containers.set(hostContainer, hostList);
        }
        tbl.cellKeys.push(key);
        tableBlocksByIndex.get(block.table.tableIndex)!.push(block);
        const cellList = this.containers.get(container) ?? [];
        cellList.push(para);
        this.containers.set(container, cellList);
      }
    }
    for (const [tableIndex, tbl] of tablesByIndex.entries()) {
      this.initTableGrid(
        tbl,
        tableBlocksByIndex.get(tableIndex) ?? [],
        (block) => containerOf(block, textBoxByParaId),
      );
    }
  }

  private initTableGrid(
    tbl: TableEntry,
    blocks: readonly FolioAIBlock[],
    cellContainerOf: (block: FolioAIBlock) => string,
  ): void {
    let maxRow = -1;
    let maxCol = 0;
    for (const b of blocks) {
      if (b.table === undefined) continue;
      if (b.table.rowIndex > maxRow) maxRow = b.table.rowIndex;
      const right = b.table.gridColumnIndex + (b.table.columnSpan ?? 1);
      if (right > maxCol) maxCol = right;
    }
    for (let c = 0; c < Math.max(1, maxCol); c += 1) {
      const col: TableColumnEntry = {
        key: `col:${String(this.nextColKey++)}`,
        tableKey: tbl.key,
      };
      tbl.columns.push(col);
      this.colByKey.set(col.key, col);
    }
    for (let r = 0; r <= maxRow; r += 1) {
      const row: TableRowEntry = {
        key: `row:${String(this.nextRowKey++)}`,
        tableKey: tbl.key,
        cells: [],
      };
      tbl.rows.push(row);
      this.rowByKey.set(row.key, row);
    }
    const seenCells = new Set<string>();
    for (const b of blocks) {
      if (b.table === undefined) continue;
      const container = cellContainerOf(b);
      if (seenCells.has(container)) continue;
      seenCells.add(container);
      const row = tbl.rows[b.table.rowIndex];
      if (row === undefined) continue;
      const left = b.table.gridColumnIndex;
      const right = left + (b.table.columnSpan ?? 1) - 1;
      const colStartKey = tbl.columns[left]?.key ?? tbl.columns.at(-1)!.key;
      const colEndKey = tbl.columns[right]?.key ?? colStartKey;
      const cell: TableCellEntry = {
        key: `cell:${String(this.nextCellKey++)}`,
        tableKey: tbl.key,
        rowKey: row.key,
        container,
        colStartKey,
        colEndKey,
      };
      row.cells.push(cell);
      this.cellByKey.set(cell.key, cell);
      this.cellByContainer.set(container, cell);
    }
  }

  tableBindingOf(snapshotBlockId: string): TableBinding | undefined {
    const para = this.byKey.get(idKey(snapshotBlockId));
    if (para?.kind !== "paragraph") return undefined;
    const cell = this.cellByContainer.get(para.container);
    if (cell === undefined) return undefined;
    return {
      tableKey: cell.tableKey,
      rowKey: cell.rowKey,
      colStartKey: cell.colStartKey,
      colEndKey: cell.colEndKey,
      cellKey: cell.key,
    };
  }

  private firstParaInContainer(container: string): ParagraphEntry | undefined {
    const list = this.containers.get(container);
    if (list === undefined) return undefined;
    for (const entry of list) {
      if (entry.kind === "paragraph") return entry;
    }
    return undefined;
  }

  private firstParaInRow(row: TableRowEntry): ParagraphEntry | undefined {
    for (const cell of row.cells) {
      const para = this.firstParaInContainer(cell.container);
      if (para !== undefined) return para;
    }
    return undefined;
  }

  private firstParaInTable(tbl: TableEntry): ParagraphEntry | undefined {
    for (const row of tbl.rows) {
      const para = this.firstParaInRow(row);
      if (para !== undefined) return para;
    }
    const fallbackKey = tbl.cellKeys.at(0);
    const fallback =
      fallbackKey === undefined ? undefined : this.byKey.get(fallbackKey);
    return fallback?.kind === "paragraph" ? fallback : undefined;
  }

  tableIdOf(tableKey: string): string | undefined {
    const tbl = this.tableByKey.get(tableKey);
    if (tbl === undefined) return undefined;
    return this.firstParaInTable(tbl)?.id;
  }

  tableRowIdOf(tableKey: string, rowKey: string): string | undefined {
    if (!this.tableByKey.has(tableKey)) return undefined;
    const row = this.rowByKey.get(rowKey);
    if (row === undefined) return undefined;
    return this.firstParaInRow(row)?.id;
  }

  tableRowGapOf(
    tableKey: string,
    rowKey: string,
    side: "before" | "after",
  ):
    | { status: "ok"; side: "before" | "after"; blockId: string }
    | { status: "skipped"; reason: "missingBlock" } {
    const tbl = this.tableByKey.get(tableKey);
    if (tbl === undefined || tbl.rows.length === 0) {
      return { status: "skipped", reason: GONE_REASON };
    }
    if (side === "before") return this.rowGapBefore(tbl, rowKey);
    const put = this.putAfterRow.get(rowKey) ?? [];
    let lastStanding: string | undefined;
    for (const candidate of put) {
      if (this.rowByKey.has(candidate)) lastStanding = candidate;
    }
    return this.rowGapAfter(tbl, lastStanding ?? put.at(-1) ?? rowKey);
  }

  private rowGapAfter(
    tbl: TableEntry,
    rowKey: string,
  ):
    | { status: "ok"; side: "before" | "after"; blockId: string }
    | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.rowByKey.get(rowKey);
    if (standing !== undefined) {
      const para = this.firstParaInRow(standing);
      if (para !== undefined) {
        return { status: "ok", side: "after", blockId: para.id };
      }
    }
    const gone = this.goneRow.get(rowKey);
    if (gone === undefined) return { status: "skipped", reason: GONE_REASON };
    if (gone.before !== undefined) return this.rowGapAfter(tbl, gone.before);
    const first = tbl.rows.at(0);
    const para = first === undefined ? undefined : this.firstParaInRow(first);
    if (para === undefined) return { status: "skipped", reason: GONE_REASON };
    return { status: "ok", side: "before", blockId: para.id };
  }

  private rowGapBefore(
    tbl: TableEntry,
    rowKey: string,
  ):
    | { status: "ok"; side: "before" | "after"; blockId: string }
    | { status: "skipped"; reason: "missingBlock" } {
    const standing = this.rowByKey.get(rowKey);
    if (standing !== undefined) {
      const para = this.firstParaInRow(standing);
      if (para !== undefined) {
        return { status: "ok", side: "before", blockId: para.id };
      }
    }
    const gone = this.goneRow.get(rowKey);
    if (gone === undefined) return { status: "skipped", reason: GONE_REASON };
    if (gone.after !== undefined) return this.rowGapBefore(tbl, gone.after);
    const last = tbl.rows.at(-1);
    const para = last === undefined ? undefined : this.firstParaInRow(last);
    if (para === undefined) return { status: "skipped", reason: GONE_REASON };
    return { status: "ok", side: "after", blockId: para.id };
  }

  tableColumnIdOf(
    tableKey: string,
    colKey: string,
    liveBlocks: readonly FolioAIBlock[],
  ):
    | { status: "ok"; blockId: string }
    | { status: "skipped"; reason: "missingBlock" } {
    const tbl = this.tableByKey.get(tableKey);
    if (tbl === undefined) return { status: "skipped", reason: GONE_REASON };
    const target = tbl.columns.findIndex((c) => c.key === colKey);
    for (const { blockId, left } of this.liveCellEdges(tbl, liveBlocks)) {
      if (left === target) return { status: "ok", blockId };
    }
    // Every row merges across the column's start: no call can name it.
    return { status: "skipped", reason: GONE_REASON };
  }

  /**
   * The grid edges of each cell of the live table, and a block that names it.
   * Read from the document as it stands, so a cell a tracked merge or deletion
   * leaves pending counts: a single call can still name it.
   */
  private *liveCellEdges(
    tbl: TableEntry,
    liveBlocks: readonly FolioAIBlock[],
  ): Generator<{ blockId: string; left: number; right: number }> {
    const own = new Set<string>();
    for (const { cells } of tbl.rows) {
      for (const { container } of cells) {
        const para = this.firstParaInContainer(container);
        if (para !== undefined) own.add(idKey(para.id));
      }
    }
    const tableIndex = liveBlocks.find(
      ({ id, table }) => table !== undefined && own.has(idKey(id)),
    )?.table?.tableIndex;
    if (tableIndex === undefined) return;
    for (const { id, kind, table } of liveBlocks) {
      if (kind === "diagnostic" || table?.tableIndex !== tableIndex) continue;
      yield {
        blockId: id,
        left: table.gridColumnIndex,
        right: table.gridColumnIndex + (table.columnSpan ?? 1),
      };
    }
  }

  tableColumnGapOf(
    tableKey: string,
    colKey: string,
    side: "before" | "after",
    liveBlocks: readonly FolioAIBlock[],
  ):
    | { status: "ok"; blockId: string; position: "before" | "after" }
    | { status: "skipped"; reason: "missingBlock" } {
    const tbl = this.tableByKey.get(tableKey);
    if (tbl === undefined || tbl.columns.length === 0) {
      return { status: "skipped", reason: GONE_REASON };
    }
    let targetCol: number | undefined;
    if (side === "before") {
      targetCol = this.colGapBefore(tbl, colKey);
    } else {
      const put = this.putAfterCol.get(colKey) ?? [];
      let lastStanding: string | undefined;
      for (const candidate of put) {
        if (this.colByKey.has(candidate)) lastStanding = candidate;
      }
      targetCol = this.colGapAfter(tbl, lastStanding ?? put.at(-1) ?? colKey);
    }
    if (targetCol === undefined) {
      return { status: "skipped", reason: GONE_REASON };
    }
    // Name the boundary by a live cell that starts there ("before") or ends
    // there ("after").
    for (const cell of this.liveCellEdges(tbl, liveBlocks)) {
      if (cell.left === targetCol)
        return { status: "ok", blockId: cell.blockId, position: "before" };
      if (cell.right === targetCol)
        return { status: "ok", blockId: cell.blockId, position: "after" };
    }
    // Every row merges across the boundary: no call can name it.
    return { status: "skipped", reason: GONE_REASON };
  }

  private colGapAfter(tbl: TableEntry, colKey: string): number | undefined {
    const idx = tbl.columns.findIndex((c) => c.key === colKey);
    if (idx >= 0) return idx + 1;
    const gone = this.goneCol.get(colKey);
    if (gone === undefined) return undefined;
    if (gone.before !== undefined) return this.colGapAfter(tbl, gone.before);
    return 0;
  }

  private colGapBefore(tbl: TableEntry, colKey: string): number | undefined {
    const idx = tbl.columns.findIndex((c) => c.key === colKey);
    if (idx >= 0) return idx;
    const gone = this.goneCol.get(colKey);
    if (gone === undefined) return undefined;
    if (gone.after !== undefined) return this.colGapBefore(tbl, gone.after);
    return tbl.columns.length;
  }

  tableCellIdOf(tableKey: string, cellKey: string): string | undefined {
    if (!this.tableByKey.has(tableKey)) return undefined;
    const cell = this.cellByKey.get(cellKey);
    if (cell === undefined) return undefined;
    return this.firstParaInContainer(cell.container)?.id;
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
   * live view (batch rule "Ranges and offsets"), so a point anchored at one translates to its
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
   * pending a tracked deletion still stand in the live view (batch rule "Ranges and offsets"), so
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

  /** The outermost table holding a snapshot paragraph. Read before any call. */
  outermostTableKeyOf(snapshotId: string): string | undefined {
    let outermost: string | undefined;
    let table = this.enclosingTableOf(idKey(snapshotId));
    while (table !== undefined) {
      outermost = table.key;
      table = this.cellTableOf(table.container);
    }
    return outermost;
  }

  private cellTableOf(container: string): TableEntry | undefined {
    const cell = this.cellByContainer.get(container);
    return cell === undefined ? undefined : this.tableByKey.get(cell.tableKey);
  }

  /** The gap an insertion beside `snapshotId` restates to (batch rule "Gaps"). */
  gapOf(
    snapshotId: string,
    side: Gap["side"],
    besideTableKey?: string,
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    const named = idKey(snapshotId);
    // Beside a table, the paragraph only names the table.
    const key =
      besideTableKey !== undefined &&
      !this.byKey.has(named) &&
      this.gone.get(named)?.type !== "joined"
        ? besideTableKey
        : named;
    if (side === "before") return this.before(key);
    const put = this.putAfter.get(named) ?? [];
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
    const cell = this.namingParagraphOf(entry);
    if (cell === undefined) {
      return { status: "skipped", reason: GONE_REASON };
    }
    return { status: "ok", gap: { side, id: cell.id, besideTable: true } };
  }

  /** The first paragraph of a table that stands, which names the table. */
  private namingParagraphOf(table: TableEntry): ParagraphEntry | undefined {
    for (const key of table.cellKeys) {
      const entry = this.byKey.get(key);
      if (entry?.kind === "paragraph") return entry;
    }
    return undefined;
  }

  /** Read where the content controls stand in the document as it is now. */
  readControls(doc: unknown): void {
    this.controls = collectContentControls(doc);
  }

  /** Read which tables a comment starts right before, as they are now. */
  readCommentedTables(doc: unknown): void {
    this.commentedTables = collectCommentedTables(doc);
  }

  private controlOf(entry: TrackedEntry): string | undefined {
    return entry.kind === "paragraph"
      ? this.controls.get(idKey(entry.id))
      : undefined;
  }

  /**
   * The place beside a content control that holds `entry`, named from the
   * control's other neighbour: a paragraph in it names a place inside it.
   */
  private outsideControl(
    entry: TrackedEntry,
    side: Gap["side"],
  ):
    { status: "ok"; gap: Gap } | { status: "skipped"; reason: "missingBlock" } {
    const list = this.containers.get(entry.container) ?? [];
    const control = this.controlOf(entry);
    let at = list.indexOf(entry);
    while (at >= 0 && at < list.length) {
      const standing = list[at];
      if (standing === undefined || this.controlOf(standing) !== control) break;
      at += side === "before" ? -1 : 1;
    }
    const neighbour = at < 0 ? undefined : list[at];
    return neighbour === undefined || this.controlOf(neighbour) !== undefined
      ? { status: "skipped", reason: GONE_REASON }
      : this.gapAddressOf(neighbour, side === "before" ? "after" : "before");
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
      if (beforeEntry !== undefined && gone.heldApart.includes(gone.before))
        return this.outsideControl(beforeEntry, "after");
      if (
        beforeEntry?.kind === "table" &&
        standsInCell(beforeEntry) &&
        gone.after !== undefined
      ) {
        return this.before(gone.after);
      }
      return this.after(gone.before);
    }
    if (gone.inControl)
      return gone.after === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : this.before(gone.after);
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
      if (afterEntry !== undefined && gone.heldApart.includes(gone.after))
        return this.outsideControl(afterEntry, "before");
      if (
        afterEntry?.kind === "table" &&
        standsInCell(afterEntry) &&
        gone.before !== undefined
      ) {
        return this.after(gone.before);
      }
      // What was put before the paragraph stood before the comment that opens
      // there; named from the table, it would go inside.
      const first =
        afterEntry?.kind === "table"
          ? this.namingParagraphOf(afterEntry)
          : undefined;
      if (
        afterEntry !== undefined &&
        first !== undefined &&
        this.commentedTables.has(idKey(first.id))
      ) {
        const list = this.containers.get(afterEntry.container) ?? [];
        const previous = list[list.indexOf(afterEntry) - 1];
        if (previous !== undefined) return this.gapAddressOf(previous, "after");
      }
      return this.before(gone.after);
    }
    if (gone.inControl)
      return gone.before === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : this.after(gone.before);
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
    const control = this.controlOf(entry);
    const neighbours = [list[at - 1], list[at + 1]].map((neighbour) =>
      control === undefined ||
      (neighbour !== undefined && this.controlOf(neighbour) === control)
        ? neighbour
        : undefined,
    );
    this.gone.set(entry.key, {
      type: "deleted",
      container: entry.container,
      before: neighbours[0]?.key,
      after: neighbours[1]?.key,
      heldApart: neighbours.flatMap((neighbour) => {
        if (neighbour === undefined) return [];
        return this.controlOf(neighbour) === control ? [] : [neighbour.key];
      }),
      inControl: control !== undefined,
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

  /** The snapshot characters of a paragraph pending deletion. */
  struckIn(blockId: string): Set<string> {
    const struck = this.paraByLiveId
      .get(idKey(blockId))
      ?.characters.filter(({ deleted }) => deleted)
      .flatMap(({ origin }) =>
        origin === null ? [] : [`${origin.key}:${String(origin.offset)}`],
      );
    return new Set(struck);
  }

  /**
   * A tracked call takes its author's own pending words out instead of
   * striking them. Of the characters it was sent to strike, keep those the
   * document records as struck.
   */
  dropTakenBack({
    blockId,
    alreadyStruck,
    before,
    after,
  }: {
    blockId: string;
    alreadyStruck: ReadonlySet<string>;
    before: string;
    after: string;
  }): void {
    const para = this.paraByLiveId.get(idKey(blockId));
    if (para === undefined) return;
    const sent = para.characters.filter(
      ({ origin, deleted }) =>
        deleted &&
        origin !== null &&
        !alreadyStruck.has(`${origin.key}:${String(origin.offset)}`),
    );
    const added = after.length - before.length;
    if (added >= sent.length) return;
    const standing =
      added <= 0
        ? new Set<number>()
        : standingIn(
            sent.map(({ origin }) =>
              origin === null
                ? ""
                : (this.snapshotText.get(origin.key)?.[origin.offset] ?? ""),
            ),
            after,
          );
    const gone = new Set(sent.filter((_, index) => !standing.has(index)));
    para.characters = para.characters.filter((ch) => !gone.has(ch));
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
    sent: ListedOperation;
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
          anchorPara !== undefined && standsInCell(anchorPara);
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
          const tbl = this.addTable(tableBlocks, anchorContainer);
          insertedEntries.push(tbl);
          addedKeys.push(tbl.key);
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
      case "deleteTable":
      case "deleteTableRow":
      case "insertTableRow":
      case "deleteTableColumn":
      case "insertTableColumn":
      case "mergeTableCells":
      case "splitTableCell": {
        this.recordTableOp({ bound, sent, mode, after });
        // Words in a cell pending removal stand struck, as those of a
        // paragraph pending deletion do, and no longer read as text.
        if (tracked)
          for (const para of this.paraByLiveId.values())
            if (afterById.get(idKey(para.id))?.text === "")
              for (const ch of para.characters) ch.deleted = true;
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

  private removeTableCellEntry(cell: TableCellEntry): void {
    const list = this.containers.get(cell.container);
    if (list !== undefined) {
      for (const child of [...list]) {
        if (child.kind === "table") {
          this.removeTableEntry(child);
        } else {
          this.removeEntry(child);
        }
      }
    }
    this.containers.delete(cell.container);
    this.cellByContainer.delete(cell.container);
    this.cellByKey.delete(cell.key);
  }

  private removeTableEntry(tbl: TableEntry): void {
    this.removeEntry(tbl);
    this.tableByKey.delete(tbl.key);
    for (const row of tbl.rows) {
      this.rowByKey.delete(row.key);
      for (const cell of row.cells) {
        this.removeTableCellEntry(cell);
      }
    }
    for (const col of tbl.columns) {
      this.colByKey.delete(col.key);
    }
  }

  private rebuildTableCellKeys(tbl: TableEntry): void {
    const keys: string[] = [];
    for (const row of tbl.rows) {
      for (const cell of row.cells) {
        const list = this.containers.get(cell.container);
        if (list === undefined) continue;
        for (const entry of list) {
          if (entry.kind === "paragraph") keys.push(entry.key);
        }
      }
    }
    tbl.cellKeys = keys;
  }

  private recordTableOp(args: {
    bound: BoundOperation;
    sent: Extract<
      ListedOperation,
      {
        type:
          | "deleteTable"
          | "deleteTableRow"
          | "insertTableRow"
          | "deleteTableColumn"
          | "insertTableColumn"
          | "mergeTableCells"
          | "splitTableCell";
      }
    >;
    mode: FolioDocumentOperationMode;
    after: readonly FolioAIBlock[];
  }): void {
    const { bound, sent, after } = args;
    const binding = bound.tableBinding;
    if (binding === undefined) return;
    const tbl = this.tableByKey.get(binding.tableKey);
    if (tbl === undefined) return;

    const afterById = new Map(
      after.filter((b) => b.kind !== "diagnostic").map((b) => [idKey(b.id), b]),
    );

    // Find the table's live `tableIndex` from any surviving paragraph of `tbl`.
    let liveTableIndex: number | undefined;
    for (const row of tbl.rows) {
      for (const cell of row.cells) {
        const p = this.firstParaInContainer(cell.container);
        const live = p === undefined ? undefined : afterById.get(idKey(p.id));
        if (live?.table !== undefined) {
          liveTableIndex = live.table.tableIndex;
          break;
        }
      }
      if (liveTableIndex !== undefined) break;
    }

    if (liveTableIndex === undefined) {
      this.removeTableEntry(tbl);
      return;
    }

    const liveTableBlocks = after.filter(
      (b) => b.kind !== "diagnostic" && b.table?.tableIndex === liveTableIndex,
    );
    let liveRowCount = 0;
    let liveColCount = 0;
    for (const b of liveTableBlocks) {
      if (b.table === undefined) continue;
      if (b.table.rowIndex + 1 > liveRowCount) {
        liveRowCount = b.table.rowIndex + 1;
      }
      const right = b.table.gridColumnIndex + (b.table.columnSpan ?? 1);
      if (right > liveColCount) liveColCount = right;
    }

    if (sent.type === "deleteTable") {
      // Tracked deletion leaves the table in place; direct deletion already
      // returned above because `liveTableIndex === undefined`.
      return;
    }

    if (sent.type === "deleteTableRow") {
      if (liveRowCount === tbl.rows.length) return;
      const anchorPara = this.paraByLiveId.get(idKey(sent.blockId));
      const anchorCell =
        anchorPara === undefined
          ? undefined
          : this.cellByContainer.get(anchorPara.container);
      const rowIdx =
        anchorCell === undefined
          ? -1
          : tbl.rows.findIndex((r) => r.key === anchorCell.rowKey);
      if (rowIdx >= 0) {
        const row = tbl.rows[rowIdx]!;
        this.goneRow.set(row.key, {
          tableKey: tbl.key,
          before: tbl.rows[rowIdx - 1]?.key,
          after: tbl.rows[rowIdx + 1]?.key,
        });
        tbl.rows.splice(rowIdx, 1);
        this.rowByKey.delete(row.key);
        const promotedCells: TableCellEntry[] = [];
        for (const cell of row.cells) {
          const p = this.firstParaInContainer(cell.container);
          if (p !== undefined && afterById.has(idKey(p.id))) {
            promotedCells.push(cell);
          } else {
            this.removeTableCellEntry(cell);
          }
        }
        this.rebuildTableCellKeys(tbl);
        this.syncTableCellsFromAfter({
          tbl,
          liveTableBlocks,
          after,
          extraOldCells: promotedCells,
        });
      }
      return;
    }

    if (sent.type === "insertTableRow") {
      const anchorPara = this.paraByLiveId.get(idKey(sent.blockId));
      const anchorLive =
        anchorPara === undefined
          ? undefined
          : afterById.get(idKey(anchorPara.id));
      const firstNewBlock = liveTableBlocks.find(
        (b) => !this.paraByLiveId.has(idKey(b.id)),
      );
      let insertedRowIdx: number;
      if (firstNewBlock?.table?.rowIndex !== undefined) {
        insertedRowIdx = firstNewBlock.table.rowIndex;
      } else if (anchorLive?.table === undefined) {
        insertedRowIdx = tbl.rows.length;
      } else {
        insertedRowIdx =
          sent.position === "before"
            ? anchorLive.table.rowIndex
            : anchorLive.table.rowIndex + 1;
      }
      const newRow: TableRowEntry = {
        key: `row:${String(this.nextRowKey++)}`,
        tableKey: tbl.key,
        cells: [],
      };
      this.rowByKey.set(newRow.key, newRow);
      const at = Math.max(0, Math.min(insertedRowIdx, tbl.rows.length));
      tbl.rows.splice(at, 0, newRow);
      if (
        bound.operation.type === "insertTableRow" &&
        bound.operation.position !== "before"
      ) {
        const existing = this.putAfterRow.get(binding.rowKey);
        if (existing === undefined)
          this.putAfterRow.set(binding.rowKey, [newRow.key]);
        else existing.push(newRow.key);
      }
      this.syncTableCellsFromAfter({ tbl, liveTableBlocks, after });
      return;
    }

    if (sent.type === "insertTableColumn") {
      const count = Math.max(1, sent.columnCount ?? 1);
      const newBlocks = liveTableBlocks.filter(
        (b) => !this.paraByLiveId.has(idKey(b.id)),
      );
      let insertAt = tbl.columns.length;
      for (const nb of newBlocks) {
        if (nb.table !== undefined && nb.table.gridColumnIndex < insertAt) {
          insertAt = nb.table.gridColumnIndex;
        }
      }
      const addedCols: TableColumnEntry[] = [];
      for (let i = 0; i < count; i += 1) {
        const col: TableColumnEntry = {
          key: `col:${String(this.nextColKey++)}`,
          tableKey: tbl.key,
        };
        addedCols.push(col);
        this.colByKey.set(col.key, col);
      }
      tbl.columns.splice(
        Math.min(insertAt, tbl.columns.length),
        0,
        ...addedCols,
      );
      if (
        bound.operation.type === "insertTableColumn" &&
        bound.operation.position !== "before"
      ) {
        const keys = addedCols.map((c) => c.key);
        const existing = this.putAfterCol.get(binding.colEndKey);
        if (existing === undefined)
          this.putAfterCol.set(binding.colEndKey, keys);
        else existing.push(...keys);
      }
      this.syncTableCellsFromAfter({ tbl, liveTableBlocks, after });
      return;
    }

    if (sent.type === "deleteTableColumn") {
      if (liveColCount === tbl.columns.length) return;
      const colIdx = tbl.columns.findIndex(
        (c) => c.key === binding.colStartKey,
      );
      if (colIdx >= 0) {
        const col = tbl.columns[colIdx]!;
        this.goneCol.set(col.key, {
          tableKey: tbl.key,
          before: tbl.columns[colIdx - 1]?.key,
          after: tbl.columns[colIdx + 1]?.key,
        });
        tbl.columns.splice(colIdx, 1);
        this.colByKey.delete(col.key);
      }
      this.syncTableCellsFromAfter({ tbl, liveTableBlocks, after });
      return;
    }

    // mergeTableCells / splitTableCell
    this.syncTableCellsFromAfter({ tbl, liveTableBlocks, after });
  }

  /** Follow a table the document gained in `container`, cells and all. */
  private addTable(
    blocks: readonly FolioAIBlock[],
    container: string,
  ): TableEntry {
    const key = `tbl:${String(this.nextTableKey++)}`;
    // Another table may have been read at this one's place.
    const cellContainerOf = (block: FolioAIBlock) =>
      `${key}/${containerOf(block)}`;
    for (const block of blocks) {
      const paragraph: ParagraphEntry = {
        kind: "paragraph",
        key: idKey(block.id),
        id: block.id,
        container: cellContainerOf(block),
        characters: written(block.text.length),
      };
      this.byKey.set(paragraph.key, paragraph);
      this.paraByLiveId.set(paragraph.key, paragraph);
      const cell = this.containers.get(paragraph.container) ?? [];
      cell.push(paragraph);
      this.containers.set(paragraph.container, cell);
    }
    const table: TableEntry = {
      kind: "table",
      key,
      container,
      cellKeys: blocks.map(({ id }) => idKey(id)),
      rows: [],
      columns: [],
    };
    this.byKey.set(key, table);
    this.tableByKey.set(key, table);
    this.initTableGrid(table, blocks, cellContainerOf);
    return table;
  }

  /**
   * Follow the nested tables a call copied: a tracked merge leaves each cell
   * as it stands and writes all they hold into the merged one.
   */
  private addCopiedNestedTables(after: readonly FolioAIBlock[]): void {
    const copies = new Map<number, FolioAIBlock[]>();
    const followed = new Set<number>();
    for (const block of after) {
      const { table } = block;
      if (table === undefined || table.tableIndex === table.outerTableIndex)
        continue;
      if (this.paraByLiveId.has(idKey(block.id)))
        followed.add(table.tableIndex);
      copies.set(table.tableIndex, [
        ...(copies.get(table.tableIndex) ?? []),
        block,
      ]);
    }
    for (const [tableIndex, blocks] of copies) {
      const last = blocks.at(-1);
      if (followed.has(tableIndex) || last === undefined) continue;
      const next = after
        .slice(after.indexOf(last) + 1)
        .find(({ table }) => table?.tableIndex === last.table?.outerTableIndex);
      const host =
        next === undefined ? undefined : this.paraByLiveId.get(idKey(next.id));
      if (host === undefined)
        return panic("The replay lost the cell around a copied table");
      const copy = this.addTable(blocks, host.container);
      const cell = this.containers.get(host.container) ?? [];
      cell.splice(cell.indexOf(host), 0, copy);
    }
  }

  /**
   * Move each nested table the document still holds to the cell it now stands
   * in: a cell ends with a paragraph, so that is the cell of the outer
   * table's first block after it.
   */
  private moveStandingNestedTables(
    cells: Iterable<TableCellEntry>,
    liveTableBlocks: readonly FolioAIBlock[],
    after: readonly FolioAIBlock[],
  ): void {
    const places = new Map(after.map((b, index) => [idKey(b.id), index]));
    const placeOf = (entry: TrackedEntry): number | undefined => {
      const para =
        entry.kind === "paragraph" ? entry : this.firstParaInTable(entry);
      return para === undefined ? undefined : places.get(idKey(para.id));
    };
    for (const cell of cells) {
      for (const child of [...(this.containers.get(cell.container) ?? [])]) {
        if (child.kind !== "table") continue;
        const place = placeOf(child);
        if (place === undefined) continue;
        const next = liveTableBlocks.find(
          (b) => (places.get(idKey(b.id)) ?? -1) > place,
        );
        const owner =
          next === undefined
            ? undefined
            : this.paraByLiveId.get(idKey(next.id));
        if (owner === undefined) {
          return panic("The replay lost the cell around a nested table");
        }
        if (owner.container === child.container) continue;
        const from = this.containers.get(child.container);
        from?.splice(from.indexOf(child), 1);
        child.container = owner.container;
        const list = this.containers.get(owner.container) ?? [];
        const at = list.findIndex((entry) => (placeOf(entry) ?? -1) > place);
        list.splice(at < 0 ? list.length : at, 0, child);
        this.containers.set(owner.container, list);
      }
    }
  }

  private syncTableCellsFromAfter({
    tbl,
    liveTableBlocks,
    after,
    extraOldCells = [],
  }: {
    tbl: TableEntry;
    liveTableBlocks: readonly FolioAIBlock[];
    after: readonly FolioAIBlock[];
    extraOldCells?: readonly TableCellEntry[];
  }): void {
    // Map existing cells by their surviving paragraphs.
    const oldCells = new Set<TableCellEntry>();
    const cellByParaId = new Map<string, TableCellEntry>();
    const collectOldCell = (cell: TableCellEntry) => {
      oldCells.add(cell);
      const list = this.containers.get(cell.container);
      if (list !== undefined) {
        for (const entry of list) {
          if (entry.kind === "paragraph") {
            cellByParaId.set(idKey(entry.id), cell);
          }
        }
      }
    };
    for (const row of tbl.rows) {
      for (const cell of row.cells) collectOldCell(cell);
    }
    for (const cell of extraOldCells) collectOldCell(cell);

    // Group live blocks by `(rowIndex, cellIndex)`.
    const grouped = new Map<string, FolioAIBlock[]>();
    for (const b of liveTableBlocks) {
      if (b.table === undefined) continue;
      const gKey = `${String(b.table.rowIndex)}:${String(b.table.cellIndex)}`;
      const list = grouped.get(gKey);
      if (list === undefined) grouped.set(gKey, [b]);
      else list.push(b);
    }

    const oldRows = [...tbl.rows];
    let liveRowCount = 0;
    for (const b of liveTableBlocks) {
      if (b.table !== undefined && b.table.rowIndex + 1 > liveRowCount) {
        liveRowCount = b.table.rowIndex + 1;
      }
    }
    // Match each live row index to the existing `TableRowEntry` whose
    // surviving cell(s) live in that row.
    const nextRows: TableRowEntry[] = [];
    const keptRows = new Set<TableRowEntry>();
    for (let r = 0; r < liveRowCount; r += 1) {
      let row: TableRowEntry | undefined;
      for (const b of liveTableBlocks) {
        if (b.table?.rowIndex !== r) continue;
        const oldCell = cellByParaId.get(idKey(b.id));
        const candidate =
          oldCell === undefined ? undefined : this.rowByKey.get(oldCell.rowKey);
        if (candidate !== undefined && !keptRows.has(candidate)) {
          row = candidate;
          break;
        }
      }
      if (row === undefined) {
        const positional = oldRows[r];
        if (positional !== undefined && !keptRows.has(positional)) {
          row = positional;
        } else {
          row = {
            key: `row:${String(this.nextRowKey++)}`,
            tableKey: tbl.key,
            cells: [],
          };
          this.rowByKey.set(row.key, row);
        }
      }
      keptRows.add(row);
      nextRows.push(row);
    }

    const keptCells = new Set<TableCellEntry>();
    const liveParaIds = new Set(liveTableBlocks.map((b) => idKey(b.id)));
    const nextCellsByRow = new Map<number, TableCellEntry[]>();

    for (const blocks of grouped.values()) {
      const first = blocks[0]!;
      if (first.table === undefined) continue;
      const r = first.table.rowIndex;
      const row = nextRows[r];
      if (row === undefined) continue;
      const left = first.table.gridColumnIndex;
      const right = left + (first.table.columnSpan ?? 1) - 1;
      const colStartKey = tbl.columns[left]?.key ?? tbl.columns.at(-1)!.key;
      const colEndKey = tbl.columns[right]?.key ?? colStartKey;

      let matched: TableCellEntry | undefined;
      for (const b of blocks) {
        const candidate = cellByParaId.get(idKey(b.id));
        if (candidate !== undefined && !keptCells.has(candidate)) {
          matched = candidate;
          break;
        }
      }

      if (matched !== undefined) {
        keptCells.add(matched);
        matched.rowKey = row.key;
        matched.colStartKey = colStartKey;
        matched.colEndKey = colEndKey;
        const list = this.containers.get(matched.container) ?? [];
        for (const b of blocks) {
          const pKey = idKey(b.id);
          const existing = this.paraByLiveId.get(pKey);
          if (existing === undefined) {
            const p: ParagraphEntry = {
              kind: "paragraph",
              key: pKey,
              id: b.id,
              container: matched.container,
              characters: written(b.text.length),
            };
            list.push(p);
            this.byKey.set(pKey, p);
            this.paraByLiveId.set(pKey, p);
          } else if (existing.container !== matched.container) {
            const prevList = this.containers.get(existing.container);
            if (prevList !== undefined) {
              const prevIdx = prevList.indexOf(existing);
              if (prevIdx >= 0) prevList.splice(prevIdx, 1);
            }
            existing.container = matched.container;
            list.push(existing);
          }
        }
        this.containers.set(matched.container, list);
        const rowCells = nextCellsByRow.get(r) ?? [];
        rowCells.push(matched);
        nextCellsByRow.set(r, rowCells);
        continue;
      }
      const cellKey = `cell:${String(this.nextCellKey++)}`;
      const cellContainer = `${tbl.key}:${cellKey}`;
      const created: TableCellEntry = {
        key: cellKey,
        tableKey: tbl.key,
        rowKey: row.key,
        container: cellContainer,
        colStartKey,
        colEndKey,
      };
      this.cellByKey.set(cellKey, created);
      this.cellByContainer.set(cellContainer, created);
      const list: TrackedEntry[] = [];
      for (const b of blocks) {
        const pKey = idKey(b.id);
        const existing = this.paraByLiveId.get(pKey);
        if (existing !== undefined) {
          existing.container = cellContainer;
          list.push(existing);
        } else {
          const p: ParagraphEntry = {
            kind: "paragraph",
            key: pKey,
            id: b.id,
            container: cellContainer,
            characters: written(b.text.length),
          };
          list.push(p);
          this.byKey.set(pKey, p);
          this.paraByLiveId.set(pKey, p);
        }
      }
      this.containers.set(cellContainer, list);
      const rowCells = nextCellsByRow.get(r) ?? [];
      rowCells.push(created);
      nextCellsByRow.set(r, rowCells);
    }

    for (let r = 0; r < nextRows.length; r += 1) {
      nextRows[r]!.cells = nextCellsByRow.get(r) ?? [];
    }
    if (nextRows.length > 0) {
      for (let i = 0; i < oldRows.length; i += 1) {
        const oldRow = oldRows[i]!;
        if (keptRows.has(oldRow)) continue;
        this.goneRow.set(oldRow.key, {
          tableKey: tbl.key,
          before: oldRows[i - 1]?.key,
          after: oldRows[i + 1]?.key,
        });
        this.rowByKey.delete(oldRow.key);
      }
      tbl.rows = nextRows;
    }

    this.moveStandingNestedTables(oldCells, liveTableBlocks, after);
    for (const oldCell of oldCells) {
      if (keptCells.has(oldCell)) {
        const list = this.containers.get(oldCell.container);
        if (list !== undefined) {
          for (const entry of [...list]) {
            if (
              entry.kind === "paragraph" &&
              !liveParaIds.has(idKey(entry.id))
            ) {
              this.removeEntry(entry);
            }
          }
        }
        continue;
      }
      this.removeTableCellEntry(oldCell);
    }
    this.addCopiedNestedTables(after);
    this.rebuildTableCellKeys(tbl);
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

const stripPrecondition = <T extends ListedOperation>(operation: T): T => {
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
  | { status: "ok"; operation: ListedOperation }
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
        bound.besideTableKey,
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
        bound.besideTableKey,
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
    case "deleteTable": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const blockId = model.tableIdOf(binding.tableKey);
      return blockId === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : { status: "ok", operation: { ...operation, blockId } };
    }
    case "deleteTableRow": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const blockId = model.tableRowIdOf(binding.tableKey, binding.rowKey);
      return blockId === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : { status: "ok", operation: { ...operation, blockId } };
    }
    case "insertTableRow": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const moved = model.tableRowGapOf(
        binding.tableKey,
        binding.rowKey,
        operation.position ?? "after",
      );
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.blockId,
          position: moved.side,
        },
      };
    }
    case "deleteTableColumn": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const moved = model.tableColumnIdOf(
        binding.tableKey,
        binding.colStartKey,
        liveSnapshot.blocks,
      );
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: { ...operation, blockId: moved.blockId },
      };
    }
    case "insertTableColumn": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const side = operation.position ?? "after";
      const colKey =
        side === "before" ? binding.colStartKey : binding.colEndKey;
      const moved = model.tableColumnGapOf(
        binding.tableKey,
        colKey,
        side,
        liveSnapshot.blocks,
      );
      if (moved.status !== "ok") return moved;
      return {
        status: "ok",
        operation: {
          ...operation,
          blockId: moved.blockId,
          position: moved.position,
        },
      };
    }
    case "splitTableCell": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const blockId = model.tableCellIdOf(binding.tableKey, binding.cellKey);
      return blockId === undefined
        ? { status: "skipped", reason: GONE_REASON }
        : { status: "ok", operation: { ...operation, blockId } };
    }
    case "mergeTableCells": {
      const binding = bound.tableBinding;
      if (binding === undefined)
        return { status: "skipped", reason: GONE_REASON };
      const blockId = model.tableCellIdOf(binding.tableKey, binding.cellKey);
      if (blockId === undefined)
        return { status: "skipped", reason: GONE_REASON };
      if (operation.rowCount === undefined) {
        const endBinding = bound.endTableBinding;
        if (endBinding === undefined) {
          return { status: "skipped", reason: GONE_REASON };
        }
        const endBlockId = model.tableCellIdOf(
          endBinding.tableKey,
          endBinding.cellKey,
        );
        if (endBlockId === undefined) {
          return { status: "skipped", reason: GONE_REASON };
        }
        return {
          status: "ok",
          operation: { ...operation, blockId, endBlockId },
        };
      }
      return { status: "ok", operation: { ...operation, blockId } };
    }
    default:
      operation satisfies never;
      return panic("Unknown modeled operation");
  }
};

/** What the replay did with one operation at its turn. */
export type ReplayedCall =
  | { status: "applied" | "skipped"; sent: ListedOperation }
  /** What it names is gone, so there was nothing to send. */
  | { status: "not sent" };

export type ReplayOptions<Reading> = {
  target: ReplayTarget;
  operations: readonly ListedOperation[];
  mode: FolioDocumentOperationMode;
  story?: FolioEditableDocumentStoryHandle;
  atomic?: boolean;
  stampForIndex?: (index: number) => RevisionStamp;
  /** What to read of the document after each operation, in running order. */
  read: (target: ReplayTarget, call: ReplayedCall) => Reading;
};

/** Each listed operation's outcome, and the document read after each. */
export type ListedReplay<Reading> = {
  outcomes: ReplayOutcome[];
  readings: Reading[];
};

type BatchStampsOptions = {
  /** The document after the batch. */
  after: {
    getChanges(): readonly { id: number; date?: string | null }[];
  };
  result: Pick<FolioDocumentOperationResult, "applied" | "nextRevisionId">;
};

/**
 * The stamps of the calls a batch stands for: its own date on each, as a
 * batch has one. An edit may take over a pending record of its own author and
 * date, so calls at other times could be answered otherwise. A batch that
 * wrote no revision shows no date; its calls still share one.
 */
export const stampsOfBatch = ({ after, result }: BatchStampsOptions) => {
  const revisions = new Set(
    result.applied.flatMap(({ revisionIds }) => revisionIds ?? []),
  );
  const date =
    after.getChanges().find((change) => revisions.has(change.id))?.date ??
    new Date().toISOString();
  const { nextRevisionId } = result;
  if (nextRevisionId === undefined)
    throw new Error("The batch does not report the next revision id");
  return (index: number): RevisionStamp => ({
    date,
    idSeed: nextRevisionId + 1000 * (index + 1),
  });
};

const applySingleCall = (
  target: ReplayTarget,
  options: {
    mode: FolioDocumentOperationMode;
    operation: ListedOperation;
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
 * `operations` in the order they take effect: listed order, with the earlier
 * half of a move, exactly one deletion and one insertion of the same
 * `moveId`, right before the later one.
 */
const inRunningOrder = (
  operations: readonly ListedOperation[],
): ListedOperation[] => {
  const halves = new Map<string, ListedOperation[]>();
  for (const operation of operations)
    if ("moveId" in operation && operation.moveId !== undefined)
      halves.set(operation.moveId, [
        ...(halves.get(operation.moveId) ?? []),
        operation,
      ]);
  const earlierOf = new Map(
    [...halves.values()].flatMap((half) => {
      const [earlier, later] = half;
      const isMove =
        half.length === 2 &&
        half.filter(({ type }) => type === "deleteBlock").length === 1;
      return isMove && earlier !== undefined && later !== undefined
        ? [[later, earlier] as const]
        : [];
    }),
  );
  const waiting = new Set(earlierOf.values());
  return operations.flatMap((operation) => {
    if (waiting.has(operation)) return [];
    const earlier = earlierOf.get(operation);
    return earlier === undefined ? [operation] : [earlier, operation];
  });
};

/** The operations that add table cells, whose paragraphs no receipt lists. */
const ADDS_CELLS: ReadonlySet<ListedOperation["type"]> = new Set([
  "insertTable",
  "insertSignatureTable",
  "insertTableRow",
  "insertTableColumn",
] as const);

/**
 * `operations`, read at `target`'s document, sent to it one at a time in
 * listed order, each restated against what the ones before it left. A move
 * runs whole at its later half. The outcomes are in listed order.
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
  // The replay follows the paragraphs it was given and those a call says it
  // put in; the cells of a table, row or column a call adds are neither.
  const strictReceipts = !operations.some(({ type }) => ADDS_CELLS.has(type));
  const textBoxByParaId =
    target.toDocument === undefined
      ? undefined
      : collectTextBoxContainers(target.toDocument().package);
  const model = new ReplayModel(initialBlocks, textBoxByParaId);
  const holdsControls =
    target.toDocument !== undefined &&
    collectContentControls(target.toDocument().package).size > 0;
  const readControls = () => {
    if (target.toDocument !== undefined)
      model.readCommentedTables(target.toDocument().package);
    if (holdsControls) model.readControls(target.toDocument?.().package);
  };
  readControls();
  // A split at either end of a paragraph splits nothing off in the document as
  // read, so what that document answers it alone is its answer at any turn.
  const answeredAlone = (operation: ListedOperation): string | undefined => {
    if (operation.type !== "splitBlock") return undefined;
    const block = initialBlocks.find(
      ({ id }) => idKey(id) === idKey(operation.blockId),
    );
    if (
      block === undefined ||
      (operation.offset > 0 && operation.offset < block.text.length)
    )
      return undefined;
    const alone = applySingleCall(target, {
      mode,
      operation,
      ...(story === undefined ? {} : { story }),
    });
    return (
      alone.skipped.at(0)?.reason ??
      panic("A split at a paragraph's end applied", { operation })
    );
  };
  const boundOperations = inRunningOrder(operations).map((operation) => {
    const preSkip = answeredAlone(operation);
    return preSkip === undefined
      ? bindOperation(operation, initialSnapshot, model)
      : { operation, snapshotBlockId: blockIdOf(operation), preSkip };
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
      readings.push(read(target, { status: "not sent" }));
      if (atomic) break;
      continue;
    }
    // The document lists no suggestion, and a suggested call takes nothing out.
    const struckBlock =
      mode !== "tracked-changes" || target.toDocument === undefined
        ? undefined
        : struckBlockOf(restated.operation);
    const struckBefore =
      struckBlock === undefined
        ? undefined
        : {
            alreadyStruck: model.struckIn(struckBlock),
            before: struckTextOf(target.toDocument?.().package, struckBlock),
          };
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
      if (struckBlock !== undefined && struckBefore !== undefined)
        model.dropTakenBack({
          blockId: struckBlock,
          ...struckBefore,
          after: struckTextOf(target.toDocument?.().package, struckBlock),
        });
      readControls();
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
      readings.push(
        read(target, { status: "skipped", sent: restated.operation }),
      );
      if (atomic) break;
      continue;
    } else {
      panic("A single call neither applied nor skipped its operation");
    }
    readings.push(
      read(target, { status: "applied", sent: restated.operation }),
    );
  }
  const listed = new Map(operations.map(({ id }, index) => [id, index]));
  return {
    outcomes: outcomes.toSorted(
      (left, right) => (listed.get(left.id) ?? 0) - (listed.get(right.id) ?? 0),
    ),
    readings,
  };
};
