/** Whole-table edits and their exact structural inverse. */
import { panic, Result } from "better-result";

import type {
  BlockContent,
  Document,
  DocumentBody,
  Paragraph,
  Table,
} from "../model/document";
import { hasIllegalXmlCharacters } from "../serialize/xmlEscape";
import {
  type BlockListAnchor,
  blockListAt,
  blockListEndsInParagraph,
  endsItsContainer,
  ownBlockListAnchor,
  type ParagraphLocation,
  sameBlockList,
  storyBody,
  storyParagraphs,
  survivingBlockListAnchor,
  updateBlockList,
  withBodyContent,
} from "./blocks";
import { validateOpsDocument } from "./contract";
import type { DocumentEdit } from "./edits";
import { equalForStaleness, structurallyEqual } from "./equality";
import { freshenIdentities } from "./identity";
import {
  collides,
  countIds,
  countKeys,
  identityKeysIn,
  idKey,
  isParaId,
  packageIdentityKeys,
  packageParagraphIds,
  paragraphIdsIn,
} from "./ids";
import { textsIn } from "./leaves";
import { cloneModel } from "./modelClone";
import { isBlockBoundary } from "./rangeBoundaries";
import {
  DOCUMENT_OP_REFUSAL_REASONS,
  DocumentOpRefusal,
  pendingParagraphMarkReason,
} from "./refusal";
import { stampInfo, WRAP_KINDS } from "./review";
import { blocksEnding, replaceStoryBody } from "./stories";
import { rowHasCellsOrOmissions } from "./tableGrid";
import {
  locateBlockInsertion,
  locateTableRow,
  tableRemovalAddress,
} from "./tableLocation";
import { rangeEndsReachingPast } from "./tableRowRemoval";
import { permitsRestoredCellFinalMark, trackTableRows } from "./tableTracking";
import {
  type DeleteTableOp,
  DOCUMENT_OP_TYPES,
  type InsertTableOp,
  OP_STORIES,
  type SetContainerBlocksOp,
  type TableInsertionPoint,
} from "./types";

type TableOp = InsertTableOp | DeleteTableOp | SetContainerBlocksOp;
type RefusalOptions = {
  op: TableOp;
  reason: DocumentOpRefusal["reason"];
  message: string;
};
const refuse = ({ op, reason, message }: RefusalOptions) =>
  Result.err(new DocumentOpRefusal({ opType: op.type, reason, message }));

const paragraphsIn = (blocks: readonly BlockContent[]): Paragraph[] =>
  storyParagraphs({ content: [...blocks] }).map(({ paragraph }) => paragraph);

/** Tables and cells must have usable content and end in a paragraph. */
const validStructure = (blocks: readonly BlockContent[]): boolean =>
  blocks.every((block) => {
    switch (block.type) {
      case "table":
        return (
          block.rows.length > 0 &&
          block.rows.every(
            (row) =>
              rowHasCellsOrOmissions(row) &&
              row.cells.every(
                (cell) =>
                  blockListEndsInParagraph(cell.content) &&
                  validStructure(cell.content),
              ),
          )
        );
      case "blockSdt":
      case "blockCustomXml":
        return validStructure(block.content);
      case "paragraph":
      case "preservedBlock":
      case "bookmarkStart":
      case "bookmarkEnd":
      case "commentRangeStart":
      case "commentRangeEnd":
      case "moveFromRangeStart":
      case "moveFromRangeEnd":
      case "moveToRangeStart":
      case "moveToRangeEnd":
        return true;
      default: {
        const unreachable: never = block;
        return unreachable;
      }
    }
  });

/** Whether `shorter` is `longer` with some of its blocks left out, in order. */
const isSubsequence = (
  shorter: readonly BlockContent[],
  longer: readonly BlockContent[],
): boolean => {
  let index = 0;
  for (const block of longer)
    if (index < shorter.length && structurallyEqual(shorter[index], block))
      index += 1;
  return index === shorter.length;
};

const fixedBlocks = (items: readonly BlockContent[]): BlockContent[] => {
  const fixed: BlockContent[] = [];
  for (const block of items) {
    if (
      block.type === "table" ||
      block.type === "paragraph" ||
      isBlockBoundary(block)
    )
      continue;
    if (block.type === "blockSdt" || block.type === "blockCustomXml")
      fixed.push({ ...block, content: fixedBlocks(block.content) });
    else fixed.push(block);
  }
  return fixed;
};

const tableBlocksForAnchor = (
  body: DocumentBody,
  list: ParagraphLocation["list"],
  anchor: BlockListAnchor,
  blocks: BlockContent[],
): readonly BlockContent[] => {
  if (sameBlockList(list, anchor.list)) return blocks;
  const replaced = updateBlockList(body.content, list, () => blocks);
  return blockListAt(replaced, anchor.list);
};

type CommitBlocksOptions = {
  document: Document;
  op: TableOp;
  anchor: BlockListAnchor;
  blocks: readonly BlockContent[];
};

const commitBlocks = ({
  document,
  op,
  anchor,
  blocks,
}: CommitBlocksOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  const body = storyBody(document, op.story);
  const before = blockListAt(body.content, anchor.list);
  if (structurallyEqual(before, blocks)) {
    return Result.ok({
      document,
      inverse: [],
      touched: { modified: [], inserted: [], removed: [] },
    });
  }
  const afterLocations = storyParagraphs({ content: [...blocks] });
  const placedAnchor = afterLocations.find(
    ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(anchor.blockId),
  );
  if (placedAnchor === undefined)
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
      message: "The structural inverse anchor must survive the edit.",
    });
  // An exact story snapshot can end in an empty control. The last paragraph
  // or table still determines whether the story has its closing paragraph.
  const exactStory =
    op.type === DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS &&
    anchor.list.length === 0;
  const ending = exactStory ? blocksEnding(blocks) : undefined;
  const hadClosingParagraph = exactStory
    ? blocksEnding(before) === "paragraph"
    : blockListEndsInParagraph(before);
  const hasClosingParagraph =
    ending === undefined
      ? blockListEndsInParagraph(blocks)
      : ending === "paragraph";
  // A structural inverse can restore an authored main story ending in a table.
  const restoresMainTable = op.story === OP_STORIES.MAIN && ending === "table";
  if (
    blocks.length === 0 ||
    !validStructure(before) ||
    !validStructure(blocks) ||
    // A container that ends in a paragraph keeps it; one a file ends with a
    // table, as a body may, is left no worse.
    (!restoresMainTable &&
      endsItsContainer(body, { list: anchor.list, index: before.length - 1 }) &&
      hadClosingParagraph &&
      !hasClosingParagraph)
  ) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      message:
        "A table has rows and cells; each cell and the story retain a final paragraph.",
    });
  }
  // A range boundary between blocks moves with the paragraphs: one that goes
  // leaves its boundaries where it was. Wrappers and captured blocks stay.
  // The exact inverse may put whole wrappers and captured blocks in or take
  // them out, as a paste of one and its undo do; it never changes one in
  // place or reorders them.
  const fixedKept =
    op.type === DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS
      ? isSubsequence(fixedBlocks(before), fixedBlocks(blocks)) ||
        isSubsequence(fixedBlocks(blocks), fixedBlocks(before))
      : structurallyEqual(fixedBlocks(before), fixedBlocks(blocks));
  if (!fixedKept) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      message:
        "A table structural inverse must preserve the surrounding captured carriers in order.",
    });
  }
  const beforeParagraphs = paragraphsIn(before);
  const afterParagraphs = afterLocations.map(({ paragraph }) => paragraph);
  const beforeById = new Map(
    beforeParagraphs.map((paragraph) => [
      idKey(paragraph.paraId ?? ""),
      paragraph,
    ]),
  );
  const afterById = new Map(
    afterParagraphs.map((paragraph) => [
      idKey(paragraph.paraId ?? ""),
      paragraph,
    ]),
  );
  if (
    [...beforeParagraphs, ...afterParagraphs].some((paragraph) => {
      const id = idKey(paragraph.paraId ?? "");
      return !structurallyEqual(
        paragraph.sectionProperties,
        (beforeById.has(id) ? afterById : beforeById).get(id)
          ?.sectionProperties,
      );
    })
  ) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.SECTION_BOUNDARY,
      message: "Table edits preserve section boundaries.",
    });
  }
  if (
    [...beforeParagraphs, ...afterParagraphs].some(
      ({ paraId }) =>
        paraId === undefined ||
        ((!beforeById.has(idKey(paraId)) || !afterById.has(idKey(paraId))) &&
          !isParaId(paraId)),
    )
  ) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_BLOCK_ID,
      message: "An added or removed paragraph needs a usable id.",
    });
  }
  if (
    [...beforeParagraphs, ...afterParagraphs].some(({ content }) =>
      textsIn(content).some(hasIllegalXmlCharacters),
    )
  ) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_TEXT,
      message: "The table holds text that cannot be written to XML.",
    });
  }
  // Removal must be invertible under the same final-mark rule as insertion.
  // Resolve a cell's terminal mark before removing the table carrying it.
  for (const location of storyParagraphs(body)) {
    const paragraph = location.paragraph;
    if (
      paragraph.pPrMark !== undefined &&
      beforeById.has(idKey(paragraph.paraId ?? "")) &&
      endsItsContainer(body, location) &&
      !permitsRestoredCellFinalMark({ body, location, opType: op.type }) &&
      !structurallyEqual(
        paragraph.pPrMark,
        afterById.get(idKey(paragraph.paraId ?? ""))?.pPrMark,
      )
    ) {
      return refuse({
        op,
        reason: DOCUMENT_OP_REFUSAL_REASONS.CONTAINER_FINAL_MARK,
        message:
          "Removing this final paragraph mark would make the structural inverse invalid.",
      });
    }
  }
  const remaining = countIds(packageParagraphIds(document.package));
  for (const id of paragraphIdsIn(before))
    remaining.set(idKey(id), (remaining.get(idKey(id)) ?? 1) - 1);
  if (collides(remaining, paragraphIdsIn(blocks))) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
      message: "A paragraph id is already used in the package.",
    });
  }
  const records = countKeys(packageIdentityKeys(document.package));
  for (const key of identityKeysIn(before))
    records.set(key, (records.get(key) ?? 1) - 1);
  const incoming = identityKeysIn(blocks);
  if (
    incoming.some((key) => (records.get(key) ?? 0) > 0) ||
    new Set(incoming).size !== incoming.length
  ) {
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.ID_COLLISION,
      message:
        "A revision or content-control id is already used in the package.",
    });
  }
  // Clone incoming values once; unchanged siblings and paragraphs keep their
  // original references, including when an inverse was read back from JSON.
  const beforeBlocksById = new Map(
    before.flatMap((block) => {
      const id = paragraphIdsIn(block).at(0);
      return id === undefined ? [] : [[idKey(id), block] as const];
    }),
  );
  const reuseParagraphs = (items: readonly BlockContent[]): BlockContent[] =>
    items.map((block): BlockContent => {
      switch (block.type) {
        case "paragraph": {
          const known = beforeById.get(idKey(block.paraId ?? ""));
          return known !== undefined && structurallyEqual(known, block)
            ? known
            : block;
        }
        case "table":
          return {
            ...block,
            rows: block.rows.map((row) => ({
              ...row,
              cells: row.cells.map((cell) => ({
                ...cell,
                content: reuseParagraphs(cell.content),
              })),
            })),
          };
        case "blockSdt":
        case "blockCustomXml":
          return { ...block, content: reuseParagraphs(block.content) };
        case "preservedBlock":
        case "bookmarkStart":
        case "bookmarkEnd":
        case "commentRangeStart":
        case "commentRangeEnd":
        case "moveFromRangeStart":
        case "moveFromRangeEnd":
        case "moveToRangeStart":
        case "moveToRangeEnd":
          return block;
        default: {
          const unreachable: never = block;
          return unreachable;
        }
      }
    });
  // A block without a paragraph id (a range boundary, a captured block) is
  // the record it already is when the list still holds it; otherwise it takes
  // an equal record no other block kept, so two equal ones keep their own.
  const unclaimed = new Set(before.filter((block) => !blocks.includes(block)));
  const unclaimedRecord = (block: BlockContent): BlockContent | undefined => {
    if (before.includes(block)) return block;
    const equal = [...unclaimed].find((candidate) =>
      structurallyEqual(candidate, block),
    );
    if (equal !== undefined) unclaimed.delete(equal);
    return equal;
  };
  const replacement = blocks.map((block) => {
    const id = paragraphIdsIn(block).at(0);
    const existing =
      id === undefined
        ? unclaimedRecord(block)
        : beforeBlocksById.get(idKey(id));
    if (existing !== undefined && structurallyEqual(existing, block))
      return existing;
    const cloned = reuseParagraphs([cloneModel(block)]).at(0);
    if (cloned === undefined)
      return panic("Cloning one block must preserve one block.");
    return cloned;
  });
  const content = updateBlockList(body.content, anchor.list, () => replacement);
  const next = replaceStoryBody({
    document,
    story: op.story,
    body: withBodyContent(body, content),
  });
  const nextBody = storyBody(next, op.story);
  const previousParagraphs = new Map(
    storyParagraphs(body).map(({ paragraph }) => [
      idKey(paragraph.paraId ?? ""),
      paragraph,
    ]),
  );
  for (const location of storyParagraphs(nextBody)) {
    const paragraph = location.paragraph;
    if (
      paragraph.pPrMark !== undefined &&
      endsItsContainer(nextBody, location) &&
      !permitsRestoredCellFinalMark({
        body: nextBody,
        location,
        opType: op.type,
      }) &&
      !structurallyEqual(
        paragraph.pPrMark,
        previousParagraphs.get(idKey(paragraph.paraId ?? ""))?.pPrMark,
      )
    ) {
      return refuse({
        op,
        reason: DOCUMENT_OP_REFUSAL_REASONS.CONTAINER_FINAL_MARK,
        message: "A table edit cannot add a final paragraph mark.",
      });
    }
  }
  const valid = validateOpsDocument(next);
  if (valid.isErr())
    return refuse({
      op,
      reason: valid.error.reason,
      message: valid.error.message,
    });
  return Result.ok({
    document: next,
    inverse: [
      {
        type: DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS,
        story: op.story,
        blockId: anchor.blockId,
        ...(placedAnchor.list.length === 0
          ? {}
          : { ancestorDepth: placedAnchor.list.length }),
        expected: replacement,
        blocks: before,
      },
    ],
    touched: {
      modified: afterParagraphs
        .filter(
          (paragraph) =>
            beforeById.has(idKey(paragraph.paraId ?? "")) &&
            !structurallyEqual(
              paragraph,
              beforeById.get(idKey(paragraph.paraId ?? "")),
            ),
        )
        .flatMap(({ paraId }) => (paraId === undefined ? [] : [paraId])),
      inserted: afterParagraphs
        .filter(({ paraId }) => !beforeById.has(idKey(paraId ?? "")))
        .flatMap(({ paraId }) => (paraId === undefined ? [] : [paraId])),
      removed: beforeParagraphs
        .filter(({ paraId }) => !afterById.has(idKey(paraId ?? "")))
        .flatMap(({ paraId }) => (paraId === undefined ? [] : [paraId])),
    },
  });
};

type InsertBesideTableOptions = {
  document: Document;
  op: InsertTableOp;
  at: Extract<
    TableInsertionPoint,
    { type: "beforeTable" | "afterTable" | "containerStart" }
  >;
};

/**
 * A table put straight before or after the innermost table holding the
 * paragraph `at` names, in the block list holding that table, or before the
 * first block of the list holding that paragraph. The list's last
 * paragraph, which stays, carries the structural inverse.
 */
const insertBesideTable = ({
  document,
  op,
  at,
}: InsertBesideTableOptions): Result<DocumentEdit, DocumentOpRefusal> => {
  if (op.terminal !== undefined)
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      message: "A table beside a table takes no terminal paragraph.",
    });
  const located = locateBlockInsertion(document, {
    type: op.type,
    story: op.story,
    at,
  });
  if (located.isErr()) return Result.err(located.error);
  const { list, index: tableIndex } = located.value;
  const body = storyBody(document, op.story);
  const blocks = [...blockListAt(body.content, list)];
  const anchor = survivingBlockListAnchor(body, list);
  if (anchor === undefined)
    return refuse({
      op,
      reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
      message: "The table's container has no surviving paragraph.",
    });
  const commit = () =>
    commitBlocks({
      document,
      op,
      anchor,
      blocks: tableBlocksForAnchor(body, list, anchor, blocks),
    });
  if (op.revision === undefined) {
    blocks.splice(tableIndex, 0, op.table);
    return commit();
  }
  const tracked = trackTableRows({
    document,
    op,
    rows: op.table.rows,
    revision: op.revision,
    newIds: op.newIds,
    kind: WRAP_KINDS.INSERTION,
  });
  if (tracked.isErr()) return Result.err(tracked.error);
  blocks.splice(tableIndex, 0, { ...op.table, rows: tracked.value });
  return commit();
};

export const applyTableOp = (
  document: Document,
  op: TableOp,
): Result<DocumentEdit, DocumentOpRefusal> => {
  const body = storyBody(document, op.story);
  switch (op.type) {
    case DOCUMENT_OP_TYPES.INSERT_TABLE: {
      const at = op.at;
      if (
        at.type === "beforeTable" ||
        at.type === "afterTable" ||
        at.type === "containerStart"
      )
        return insertBesideTable({ document, op, at });
      if (at.type !== "before" && at.type !== "after")
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
          message: "Insert before or after a paragraph.",
        });
      const anchor = storyParagraphs(body).find(
        ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(at.blockId),
      );
      if (anchor === undefined)
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
          message: "The table insertion anchor does not exist.",
        });
      const blocks = [...blockListAt(body.content, anchor.list)];
      const terminal = op.at.type === "after" && endsItsContainer(body, anchor);
      if (op.terminal !== undefined && !terminal) {
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
          message:
            "A terminal insertion must follow its container's final paragraph.",
        });
      }
      if (terminal && op.terminal === undefined) {
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
          message:
            "A terminal table insertion supplies the preceding paragraph id.",
        });
      }
      let preceding: Paragraph | undefined;
      if (op.terminal !== undefined) {
        if (
          op.revision !== undefined &&
          anchor.paragraph.pPrMark !== undefined
        ) {
          return refuse({
            op,
            reason: pendingParagraphMarkReason(anchor.paragraph.pPrMark),
            message: "The final paragraph already carries a mark revision.",
          });
        }
        preceding = {
          type: "paragraph",
          paraId: op.terminal.beforeBlockId,
          ...(anchor.paragraph.formatting === undefined
            ? {}
            : { formatting: anchor.paragraph.formatting }),
          content: anchor.paragraph.content,
        };
        blocks.splice(anchor.index, 1, preceding, op.table, {
          ...anchor.paragraph,
          content: [],
        });
      } else {
        blocks.splice(
          anchor.index + (op.at.type === "after" ? 1 : 0),
          0,
          op.table,
        );
      }
      if (op.revision === undefined)
        return commitBlocks({
          document,
          op,
          anchor: ownBlockListAnchor(anchor),
          blocks,
        });
      const tracked = trackTableRows({
        document,
        op,
        rows: op.table.rows,
        revision: op.revision,
        newIds: op.newIds,
        kind: WRAP_KINDS.INSERTION,
      });
      if (tracked.isErr()) return Result.err(tracked.error);
      const direct = commitBlocks({
        document,
        op,
        anchor: ownBlockListAnchor(anchor),
        blocks,
      });
      if (direct.isErr()) return direct;
      const table: Table = { ...op.table, rows: tracked.value };
      const tableIndex = anchor.index + (op.at.type === "after" ? 1 : 0);
      blocks[tableIndex] = table;
      if (preceding !== undefined) {
        const outside = new Set(packageIdentityKeys(document.package));
        for (const key of identityKeysIn(anchor.paragraph)) outside.delete(key);
        for (const key of identityKeysIn(table)) outside.add(key);
        const fresh = freshenIdentities({
          before: [anchor.paragraph],
          after: [
            {
              ...preceding,
              pPrMark: { kind: "ins", info: stampInfo(op.revision) },
            },
          ],
          newIds: op.newIds ?? {},
          usedElsewhere: () => outside,
        });
        switch (fresh.kind) {
          case "needsIds":
            return refuse({
              op,
              reason: DOCUMENT_OP_REFUSAL_REASONS.NEEDS_NEW_IDS,
              message:
                "The preceding table break needs an additional revision id.",
            });
          case "invalidId":
            return refuse({
              op,
              reason: DOCUMENT_OP_REFUSAL_REASONS.INVALID_NEW_ID,
              message: "The preceding table break has an invalid revision id.",
            });
          case "fresh": {
            const paragraph = fresh.paragraphs.at(0);
            if (paragraph === undefined)
              return panic(
                "A terminal table insertion must retain its preceding paragraph.",
              );
            blocks[anchor.index] = paragraph;
            break;
          }
          default: {
            const unreachable: never = fresh;
            return unreachable;
          }
        }
      }
      return commitBlocks({
        document,
        op,
        anchor: ownBlockListAnchor(anchor),
        blocks,
      });
    }
    case DOCUMENT_OP_TYPES.DELETE_TABLE: {
      const located = locateTableRow(document, op);
      if (located.isErr()) return Result.err(located.error);
      const location = located.value;
      if (
        op.expected !== undefined &&
        !equalForStaleness(location.table, op.expected)
      )
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STALE,
          message: "The table to remove has changed.",
        });
      const blocks = [...blockListAt(body.content, location.list)];
      const removal = tableRemovalAddress({ body, story: op.story, location });
      if (removal === undefined)
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.EMPTY_BLOCK_LIST,
          message:
            "Removing the table must leave a surviving paragraph in its container.",
        });
      const { anchor, terminal } = removal;
      if (op.revision === undefined) {
        blocks.splice(
          location.index,
          1,
          ...(terminal === undefined ? [] : [terminal]),
        );
        // The table's ends of ranges reaching past it stay where it was: at
        // the end of the paragraph before it, else at the start of the next.
        // Boundaries that would cross an intervening block, range boundary, or
        // section break stay in the table's gap so pairs cannot invert.
        const ends = rangeEndsReachingPast(location.table);
        const before = blocks[location.index - 1]?.type === "paragraph";
        const at = before
          ? location.index - 1
          : blocks.findIndex(
              (block, index) =>
                index >= location.index && block.type === "paragraph",
            );
        const host = blocks[at];
        const keepsGap =
          host?.type === "paragraph" &&
          (before ? host.sectionProperties !== undefined : at > location.index);
        const standing = keepsGap
          ? ends.filter((end) => end.type !== "commentReference")
          : [];
        const inlineEnds = keepsGap
          ? ends.filter((end) => end.type === "commentReference")
          : ends;
        if (inlineEnds.length > 0 && host?.type === "paragraph")
          blocks[at] = {
            ...host,
            content: before
              ? [...host.content, ...inlineEnds]
              : [...inlineEnds, ...host.content],
          };
        else if (inlineEnds.length > 0) {
          const boundaries = inlineEnds.filter(
            (end) => end.type !== "commentReference",
          );
          if (boundaries.length === inlineEnds.length)
            blocks.splice(location.index, 0, ...boundaries);
          // A comment reference needs a paragraph, so reuse the removed
          // table's addressed paragraph when no sibling can host it.
          else
            blocks.splice(location.index, 0, {
              type: "paragraph",
              paraId: op.blockId,
              content: inlineEnds,
            });
        }
        if (standing.length > 0) blocks.splice(location.index, 0, ...standing);
      } else {
        // A row already suggested for deletion keeps its own suggestion; the
        // table's deletion marks every other row.
        const pending = location.table.rows.filter(
          (row) => row.structuralChange?.type !== "tableRowDeletion",
        );
        if (pending.length === 0)
          return refuse({
            op,
            reason: DOCUMENT_OP_REFUSAL_REASONS.NO_CHANGE,
            message:
              "Every row of the table is already suggested for deletion.",
          });
        const tracked = trackTableRows({
          document,
          op,
          rows: pending,
          revision: op.revision,
          newIds: op.newIds,
          kind: WRAP_KINDS.DELETION,
        });
        if (tracked.isErr()) return Result.err(tracked.error);
        const marked = [...tracked.value];
        blocks[location.index] = {
          ...location.table,
          rows: location.table.rows.map((row) =>
            row.structuralChange?.type === "tableRowDeletion"
              ? row
              : (marked.shift() ?? panic("A tracked deletion lost its row.")),
          ),
        };
      }
      return commitBlocks({
        document,
        op,
        anchor,
        blocks: tableBlocksForAnchor(body, location.list, anchor, blocks),
      });
    }
    case DOCUMENT_OP_TYPES.SET_CONTAINER_BLOCKS: {
      const anchor = storyParagraphs(body).find(
        ({ paragraph }) => idKey(paragraph.paraId ?? "") === idKey(op.blockId),
      );
      if (anchor === undefined)
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.BLOCK_NOT_FOUND,
          message: "The structural inverse anchor does not exist.",
        });
      const depth = op.ancestorDepth ?? 0;
      if (
        !Number.isSafeInteger(depth) ||
        depth < 0 ||
        depth > anchor.list.length
      )
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STRUCTURE_MISMATCH,
          message:
            "The structural inverse anchor has no such enclosing block list.",
        });
      const list = anchor.list.slice(0, anchor.list.length - depth);
      const before = blockListAt(body.content, list);
      if (!equalForStaleness(before, op.expected))
        return refuse({
          op,
          reason: DOCUMENT_OP_REFUSAL_REASONS.STALE,
          message: "The container blocks have changed.",
        });
      return commitBlocks({
        document,
        op,
        anchor: {
          list,
          blockId: op.blockId,
          ...(depth === 0 ? {} : { ancestorDepth: depth }),
        },
        blocks: op.blocks,
      });
    }
    default: {
      const unreachable: never = op;
      return unreachable;
    }
  }
};
