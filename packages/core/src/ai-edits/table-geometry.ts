/**
 * A table's own properties, read and matched across two documents.
 *
 * `w:tblPr`, `w:trPr` and `w:tcPr` are the part of a table no block carries: a
 * paragraph snapshot says which cell it sits in and nothing about the cell's
 * width, span, shading, borders or margins, nor about the row's height or
 * header flag, nor about the table's own width, indent, justification,
 * borders, cell margins, look or style. A comparison that reproduces every
 * word and none of that hands back a table that is not the one it was compared
 * to.
 *
 * Two things happen here. {@link projectTableGeometry} renders those
 * properties as text, so the round-trip self-check sees a lost property the
 * same way it sees a lost paragraph. {@link matchTableGeometry} moves them:
 * where a paired table, row or cell differs from the one it pairs with, the
 * target's properties are written and the previous set is recorded as
 * `w:tblPrChange` / `w:trPrChange` / `w:tcPrChange`, which is what a reject
 * restores.
 *
 * The scope of each is not a hand-kept list. It is exactly the attrs a reject
 * of the matching change element restores, read off the reject patches
 * themselves — so a property that reject can restore is a property the
 * comparison carries and checks, and the three can never drift apart.
 */

import type { Node as PMNode } from "prosemirror-model";
import type { Transaction } from "prosemirror-state";

import type { PropertyRevisionKind } from "@stll/docx-core/model";
import {
  DOCUMENT_OP_TYPES,
  type FormattingPatch,
  type OpStory,
  type SetCellPropsOp,
  type SetRowPropsOp,
  type SetTablePropsOp,
} from "@stll/docx-core/ops";

import {
  expectTableAttrs,
  expectTableCellAttrs,
  expectTableRowAttrs,
} from "../prosemirror/attrs";
import {
  tableCellRejectAttrPatch,
  tableRejectAttrPatch,
  tableRowRejectAttrPatch,
} from "../prosemirror/commands/propertyChangeScope";
import {
  cellMarginsToAttrs,
  renderedCellMargins,
  rowExceptionCellMargins,
  type TableCellMarginsAttrs,
} from "../prosemirror/conversion/effectiveTableCellFormatting";
import {
  tableAttrsToFormatting,
  tableCellAttrsToFormatting,
  tableRowAttrsToFormatting,
} from "../prosemirror/conversion/fromProseDoc";
import { markStructuralChange } from "../prosemirror/paragraphChangeTrackerMeta";
import type { TableCellAttrs } from "../prosemirror/schema/nodes";
import type {
  TableCellFormatting,
  TableFormatting,
  TableRowFormatting,
} from "../types/document";
import { canonicalJson } from "../utils/canonicalJson";
import type { FolioStoryTable } from "./snapshot";

const ORIGINAL_FORMATTING = "_originalFormatting";

/**
 * The formatting a parser stored verbatim for the save path. It is deliberately
 * outside every projection below: a document saved by an editor materializes
 * style-resolved properties into its own `w:tcPr`, so two packages that render
 * the same table can store different formatting for it, and comparing what was
 * stored would report a difference no redline can or should represent. What is
 * compared is the effective set the properties resolve to.
 */
const withoutOriginalFormatting = (keys: readonly string[]): string[] =>
  keys.filter((key) => key !== ORIGINAL_FORMATTING);

/**
 * Attrs a `w:tblPrChange` reject restores, and therefore the attrs a match
 * writes and the projection reads. `columnWidths` is deliberately outside
 * them: the grid is `w:tblGrid`, not `w:tblPr`, and the editable model has no
 * `w:tblGridChange` to record a change of it against.
 */
const TABLE_SCOPED_ATTRS = withoutOriginalFormatting(
  Object.keys(tableRejectAttrPatch(undefined)),
);
const ROW_SCOPED_ATTRS = withoutOriginalFormatting(
  Object.keys(tableRowRejectAttrPatch(undefined)),
);
const CELL_SCOPED_ATTRS = withoutOriginalFormatting(
  Object.keys(tableCellRejectAttrPatch(undefined, undefined)),
);

/**
 * `false` and absent are the same thing for every property in scope here: they
 * are all presence flags (`w:tblHeader`, `w:hidden`, `w:noWrap`), and a parser
 * that materializes an absent one as `false` must not read as a difference
 * from one that leaves it unset.
 */
const scopedAttrs = (
  attrs: Record<string, unknown>,
  keys: readonly string[],
): Record<string, unknown> => {
  const scoped: Record<string, unknown> = {};
  for (const key of keys) {
    const value = attrs[key];
    scoped[key] = value === false ? null : (value ?? null);
  }
  return scoped;
};

/** Where a cell sits: which table, which row of it, which cell of that row. */
export type TableCellCoordinate = {
  tableIndex: number;
  rowIndex: number;
  cellIndex: number;
};

/** One base cell and the target cell it was aligned with. */
export type TableGeometryPairing = {
  base: TableCellCoordinate;
  target: TableCellCoordinate;
};

type MatchTableGeometryOptions = {
  tr: Transaction;
  /** The base story's tables, with the positions the transaction will write at. */
  baseTables: readonly FolioStoryTable[];
  /** The target story's tables, by the same index the pairings name. */
  targetTables: ReadonlyMap<number, PMNode>;
  pairings: readonly TableGeometryPairing[];
  revision: { author: string; date: string; idSeed: number };
};

export type MatchTableGeometryResult = {
  /** First revision id a following batch may allocate. */
  nextRevisionId: number;
  /** Tables, rows and cells whose properties the match moved. */
  matched: number;
};

/**
 * What the comparison does with each property revision the model carries.
 * Total over them, so a revision the model gains is classified here rather
 * than silently left out of the geometry it belongs to.
 */
const PROPERTY_REVISION_DISPOSITIONS = {
  tablePropertyChange: "moved-by-a-geometry-scope",
  tableRowPropertyChange: "moved-by-a-geometry-scope",
  tableCellPropertyChange: "moved-by-a-geometry-scope",
  // `w:tblPrEx` is the table's own properties as one row restates them,
  // carried whole rather than as attrs the editor surfaces. Nothing in the
  // scopes below can read or write it, and a comparison that moved half of it
  // would leave a row rejecting to a third document.
  tablePropertyExceptionChange: "carried-whole-not-compared",
  paragraphPropertyChange: "owned-by-the-block-comparison",
  paragraphMarkPropertyChange: "owned-by-the-block-comparison",
  sectionPropertyChange: "owned-by-the-section-comparison",
  runPropertyChange: "owned-by-the-inline-comparison",
} as const satisfies Record<PropertyRevisionKind, string>;

/** The revisions a geometry scope below moves, derived from the dispositions. */
type GeometryPropertyRevisionKind = {
  [
    Kind in PropertyRevisionKind
  ]: (typeof PROPERTY_REVISION_DISPOSITIONS)[Kind] extends "moved-by-a-geometry-scope"
    ? Kind
    : never;
}[PropertyRevisionKind];

type PropertyChangeTarget = {
  position: number;
  attrs: Record<string, unknown>;
  changeAttr: "tblPrChange" | "trPrChange" | "tcPrChange";
  changeType: GeometryPropertyRevisionKind;
  previousFormatting: unknown;
  modelOperation: (address: GeometryOperationAddress) => TableGeometryOperation;
  /**
   * A paragraph directly in the paired base cell: what a model operation
   * addresses the cell, its row and its table by.
   */
  anchorParaId: string | undefined;
};

const childPositions = (node: PMNode, start: number): number[] => {
  const positions: number[] = [];
  let offset = start + 1;
  node.forEach((child) => {
    positions.push(offset);
    offset += child.nodeSize;
  });
  return positions;
};

type GeometryOperationAddress = Pick<
  SetTablePropsOp,
  "story" | "blockId" | "revision"
>;

type PropertyScope<TFormatting extends object> = {
  operation: (
    address: GeometryOperationAddress,
    patch: FormattingPatch<TFormatting>,
  ) => TableGeometryOperation;
  keys: readonly string[];
  /** The semantic property set this scope can carry through a revision. */
  signatureOf: (node: PMNode) => string;
  /**
   * The property set a node's attrs serialize to — what its `w:tblPr` /
   * `w:trPr` / `w:tcPr` would say. It is the record a change element has to
   * store, because it holds the EFFECTIVE properties: some of a cell's come
   * from the table or a table style rather than from its own element, and a
   * record built from what the parser stored would not restore them.
   */
  formattingOf: (node: PMNode) => TFormatting | undefined;
  /** What a reject of this change element restores, from a stored property set. */
  rejectPatch: (
    previousFormatting: TFormatting | undefined,
    liveFormatting: TFormatting | undefined,
  ) => Record<string, unknown>;
  changeAttr: PropertyChangeTarget["changeAttr"];
  changeType: PropertyChangeTarget["changeType"];
};

/**
 * `Node["attrs"]` is an open record, and the converters below want the node
 * type's own shape. The two span counts are the only members the schema always
 * carries a value for, so naming them is what turns the record into one.
 */
const cellAttrsOf = (node: PMNode): TableCellAttrs => ({
  ...effectiveAttrs(node),
  colspan:
    typeof node.attrs["colspan"] === "number" ? node.attrs["colspan"] : 1,
  rowspan:
    typeof node.attrs["rowspan"] === "number" ? node.attrs["rowspan"] : 1,
});

/**
 * The node's attrs with the style cascade's own values cleared, so the
 * converter treats every effective value as one the node states.
 *
 * A change element stores the COMPLETE previous property set and a reject
 * rebuilds the live properties from it alone, so the record has to hold what
 * the node renders with — including a border its table style supplied. The
 * save path wants the opposite (write only what the node states, or the
 * inherited value becomes an override), which is what the resolved companions
 * are for; a record is the one place they get in the way.
 */
const effectiveAttrs = (node: PMNode): Record<string, unknown> => ({
  ...node.attrs,
  _resolvedBorders: null,
  _resolvedMargins: null,
  _resolvedVerticalAlign: null,
  _resolvedCellMargins: null,
});

const TABLE_SCOPE = {
  operation: (address, patch) => ({
    ...address,
    type: DOCUMENT_OP_TYPES.SET_TABLE_PROPS,
    patch,
  }),
  keys: TABLE_SCOPED_ATTRS,
  signatureOf: (node) =>
    formattingProjection(tableAttrsToFormatting(effectiveAttrs(node))),
  formattingOf: (node) => tableAttrsToFormatting(effectiveAttrs(node)),
  rejectPatch: (previousFormatting) => tableRejectAttrPatch(previousFormatting),
  changeAttr: "tblPrChange",
  changeType: "tablePropertyChange",
} as const satisfies PropertyScope<TableFormatting>;

const ROW_SCOPE = {
  operation: (address, patch) => ({
    ...address,
    type: DOCUMENT_OP_TYPES.SET_ROW_PROPS,
    patch,
  }),
  keys: ROW_SCOPED_ATTRS,
  signatureOf: (node) => scopedValues(node.attrs, ROW_SCOPED_ATTRS),
  formattingOf: (node) => tableRowAttrsToFormatting(node.attrs),
  rejectPatch: (previousFormatting) =>
    tableRowRejectAttrPatch(previousFormatting),
  changeAttr: "trPrChange",
  changeType: "tableRowPropertyChange",
} as const satisfies PropertyScope<TableRowFormatting>;

const CELL_SCOPE = {
  operation: ({ blockId, ...rest }, patch) => ({
    type: DOCUMENT_OP_TYPES.SET_CELL_PROPS,
    ...rest,
    cells: [{ blockId, patch }],
  }),
  keys: CELL_SCOPED_ATTRS,
  signatureOf: (node) => scopedValues(node.attrs, CELL_SCOPED_ATTRS),
  formattingOf: (node) => tableCellAttrsToFormatting(cellAttrsOf(node)),
  rejectPatch: (previousFormatting, liveFormatting) =>
    tableCellRejectAttrPatch(previousFormatting, liveFormatting),
  changeAttr: "tcPrChange",
  changeType: "tableCellPropertyChange",
} as const satisfies PropertyScope<TableCellFormatting>;

// The scopes and the dispositions have to name the same revisions: the object
// literal's excess-property check rejects a scope for a revision the
// dispositions do not move, and the Record rejects one the dispositions move
// and no scope carries.
const GEOMETRY_SCOPES = {
  tablePropertyChange: TABLE_SCOPE,
  tableRowPropertyChange: ROW_SCOPE,
  tableCellPropertyChange: CELL_SCOPE,
} as const satisfies Record<
  GeometryPropertyRevisionKind,
  | PropertyScope<TableFormatting>
  | PropertyScope<TableRowFormatting>
  | PropertyScope<TableCellFormatting>
>;

const scopedValues = (
  attrs: Record<string, unknown>,
  keys: readonly string[],
): string => canonicalJson(scopedAttrs(attrs, keys));

/**
 * `sourceXml` and `gridSourceXml` record byte-exact captures; they are
 * deliberately excluded from a tracked formatting decision. Every other
 * parsed property is serializer-supported and belongs in the complete old
 * property set Word stores in a property-change element.
 *
 * Compare margins by rendered side, including the fallback for an omitted
 * side of the table's cell margins.
 */
const semanticFormatting = (
  formatting: TableFormatting | undefined,
): Record<string, unknown> => {
  const {
    sourceXml: _sourceXml,
    gridSourceXml: _gridSourceXml,
    cellMargins,
    ...properties
  } = formatting ?? {};
  return {
    ...properties,
    cellMargins: renderedCellMargins({
      cell: undefined,
      table: cellMargins && cellMarginsToAttrs(cellMargins),
    }),
  };
};

const formattingProjection = (
  formatting: TableFormatting | undefined,
): string => canonicalJson(semanticFormatting(formatting));

/** A cell's properties, its margins as the ones it renders with. */
const cellProjection = (
  cell: PMNode,
  tableMargins: TableCellMarginsAttrs | undefined,
): string =>
  canonicalJson({
    colspan: cell.attrs["colspan"],
    rowspan: cell.attrs["rowspan"],
    ...scopedAttrs(cell.attrs, CELL_SCOPED_ATTRS),
    margins: renderedCellMargins({
      cell: expectTableCellAttrs(cell).margins,
      table: tableMargins,
    }),
  });

/**
 * A row's properties and its cells'. A cell's margins fall back to the row's
 * `w:tblPrEx/w:tblCellMar` over the table's, as layout reads them.
 */
const rowProjection = (
  row: PMNode,
  tableMargins: TableCellMarginsAttrs | undefined,
): string => {
  const margins = rowExceptionCellMargins(
    tableMargins,
    expectTableRowAttrs(row)._tablePropertyExceptions?.cellMargins,
  );
  const cells: string[] = [];
  row.forEach((cell) => {
    cells.push(cellProjection(cell, margins));
  });
  return `${canonicalJson(scopedAttrs(row.attrs, ROW_SCOPED_ATTRS))}|${cells.join("|")}`;
};

/**
 * One line per table, in the document order tables are numbered in: the
 * table's own properties, then each row's and each cell's. Nested tables get
 * their own lines rather than being folded into their parent's, so a
 * difference names the table it is in.
 */
export const projectTableGeometry = (
  tables: readonly FolioStoryTable[],
): string[] =>
  tables.map(({ node }) => {
    const rows: string[] = [];
    const { cellMargins } = expectTableAttrs(node);
    node.forEach((row) => {
      rows.push(rowProjection(row, cellMargins));
    });
    return `${formattingProjection(TABLE_SCOPE.formattingOf(node))}#${rows.join("#")}`;
  });

/**
 * One node's properties, matched to the node it was paired with, or `null`
 * when the difference cannot be recorded.
 *
 * A change element stores the COMPLETE previous property set, and rejecting it
 * rebuilds the live properties from that record alone. So the record is built
 * from what the node would SERIALIZE, not from what its parser stored: a cell
 * inherits borders and margins from the table and from a table style, and a
 * record that omitted them would reject to a third document.
 *
 * The check is direct, and it is what keeps the round trip exact: rebuild the
 * live values from the record and see whether they come back. Where they do
 * not, the difference is left alone rather than written as a revision that
 * cannot be undone.
 */
type PropertyChangeOptions<TFormatting extends object> = {
  base: PMNode;
  target: PMNode;
  position: number;
  scope: PropertyScope<TFormatting>;
  anchorParaId: string | undefined;
};

// The redline keeps the base package's styles. A target that omits its
// margins must not inherit a different inset on reopening that package.
const tableWithPortableMargins = (base: PMNode, target: PMNode): PMNode => {
  const prior = expectTableAttrs(base).cellMargins;
  const next = expectTableAttrs(target).cellMargins;
  if (!prior || next) return target;
  const cellMargins = renderedCellMargins({ cell: undefined, table: next });
  return target.type.create(
    { ...target.attrs, cellMargins },
    target.content,
    target.marks,
  );
};

const propertyChangeFor = <TFormatting extends object>({
  base,
  target: pairedTarget,
  position,
  scope,
  anchorParaId,
}: PropertyChangeOptions<TFormatting>): PropertyChangeTarget | null => {
  const target =
    scope.changeType === "tablePropertyChange"
      ? tableWithPortableMargins(base, pairedTarget)
      : pairedTarget;
  const live = scopedValues(base.attrs, scope.keys);
  const previousFormatting = scope.formattingOf(base);
  const targetFormatting = scope.formattingOf(target);
  if (scope.signatureOf(base) === scope.signatureOf(target)) {
    return null;
  }
  if (
    scopedValues(
      scope.rejectPatch(previousFormatting, previousFormatting),
      scope.keys,
    ) !== live
  ) {
    return null;
  }
  return {
    position,
    // The target's effective values, and the formatting THEY serialize to, so
    // the two stay consistent: a document saved by an editor materializes
    // style-resolved properties into its own element, and only the effective
    // set is comparable across two packages.
    attrs: {
      ...scopedAttrs(target.attrs, scope.keys),
      [ORIGINAL_FORMATTING]: targetFormatting ?? null,
    },
    changeAttr: scope.changeAttr,
    changeType: scope.changeType,
    previousFormatting,
    modelOperation: (address) =>
      scope.operation(
        address,
        patchTo({
          live: previousFormatting,
          target: targetFormatting,
          fixed: FIXED_KEYS[scope.changeType],
        }),
      ),
    anchorParaId,
  };
};

/**
 * The paragraph id of the last paragraph in a cell, through the block content
 * controls and other wrappers around it but outside any nested table: a
 * table operation addressed by a paragraph selects the innermost table that
 * holds it, even through block wrappers.
 */
const cellAnchorParaId = (cell: PMNode): string | undefined => {
  let paraId: string | undefined;
  cell.descendants((node) => {
    if (node.type.name === "table") return false;
    if (node.type.name !== "paragraph") return true;
    const id: unknown = node.attrs["paraId"];
    if (typeof id === "string") paraId = id;
    return false;
  });
  return paraId;
};

/**
 * Copy a paired table's, row's and cell's properties from the document it was
 * compared against, recording the previous set so a reject restores it.
 *
 * Pairings name cells, because that is what the block alignment resolves; the
 * row and the table each cell sits in are matched with it. A property set that
 * already agrees is left alone, so an unchanged table produces no revision.
 *
 * `colspan` / `rowspan` never move: they shape the table map, and changing one
 * without restructuring the rows around it leaves the map inconsistent with
 * its own grid. That is the rule a reject of a `w:tcPrChange` follows too.
 */
const planTableGeometry = ({
  baseTables,
  targetTables,
  pairings,
}: Pick<
  MatchTableGeometryOptions,
  "baseTables" | "targetTables" | "pairings"
>): PropertyChangeTarget[] => {
  const baseByIndex = new Map(baseTables.map((table) => [table.index, table]));
  const targets: PropertyChangeTarget[] = [];
  const claimed = new Set<number>();

  const consider = <TFormatting extends object>(
    options: PropertyChangeOptions<TFormatting>,
  ): void => {
    if (claimed.has(options.position)) return;
    claimed.add(options.position);
    const change = propertyChangeFor(options);
    if (change) targets.push(change);
  };

  for (const { base, target } of pairings) {
    const baseTable = baseByIndex.get(base.tableIndex);
    const targetTable = targetTables.get(target.tableIndex);
    if (!baseTable || !targetTable) {
      continue;
    }
    const baseRow = baseTable.node.maybeChild(base.rowIndex);
    const targetRow = targetTable.maybeChild(target.rowIndex);
    const rowPosition = childPositions(baseTable.node, baseTable.start)[
      base.rowIndex
    ];
    if (!baseRow || !targetRow || rowPosition === undefined) {
      continue;
    }
    const baseCell = baseRow.maybeChild(base.cellIndex);
    const targetCell = targetRow.maybeChild(target.cellIndex);
    const cellPosition = childPositions(baseRow, rowPosition)[base.cellIndex];
    if (!baseCell || !targetCell || cellPosition === undefined) {
      continue;
    }
    const anchorParaId = cellAnchorParaId(baseCell);
    consider({
      base: baseTable.node,
      target: targetTable,
      position: baseTable.start,
      scope: GEOMETRY_SCOPES.tablePropertyChange,
      anchorParaId,
    });
    consider({
      base: baseRow,
      target: targetRow,
      position: rowPosition,
      scope: GEOMETRY_SCOPES.tableRowPropertyChange,
      anchorParaId,
    });
    consider({
      base: baseCell,
      target: targetCell,
      position: cellPosition,
      scope: GEOMETRY_SCOPES.tableCellPropertyChange,
      anchorParaId,
    });
  }
  return targets;
};

export const matchTableGeometry = ({
  tr,
  baseTables,
  targetTables,
  pairings,
  revision,
}: MatchTableGeometryOptions): MatchTableGeometryResult => {
  const targets = planTableGeometry({ baseTables, targetTables, pairings });
  let revisionId = revision.idSeed;
  for (const target of targets) {
    const node = tr.doc.nodeAt(target.position);
    if (!node) {
      continue;
    }
    tr.setNodeMarkup(target.position, undefined, {
      ...node.attrs,
      ...target.attrs,
      [target.changeAttr]: [
        {
          type: target.changeType,
          info: {
            id: revisionId,
            author: revision.author,
            date: revision.date,
          },
          ...(target.previousFormatting != null && {
            previousFormatting: target.previousFormatting,
          }),
        },
      ],
    });
    revisionId += 1;
  }
  if (revisionId > revision.idSeed) {
    // A property change writes no paragraph, and the incremental save reuses
    // a part whose paragraphs did not change. Saying the table's structure
    // moved is what makes the save rewrite it.
    markStructuralChange(tr);
  }
  return { nextRevisionId: revisionId, matched: targets.length };
};

/**
 * Keys a property operation cannot write: they shape the grid or hold the
 * source's own markup, and move only through a topology operation, as the
 * transaction above never moves a span.
 */
export const FIXED_KEYS: Record<
  GeometryPropertyRevisionKind,
  readonly string[]
> = {
  tablePropertyChange: [
    "sourceXml",
    "gridSourceXml",
    "gridChange",
    "preserved",
  ],
  tableRowPropertyChange: [
    "sourceXml",
    "gridBefore",
    "gridAfter",
    "preserved",
    "preservedAttributes",
  ],
  tableCellPropertyChange: [
    "sourceXml",
    "gridSpan",
    "vMerge",
    "preserved",
    "preservedAttributes",
  ],
};

type PatchToOptions<Formatting> = {
  live: Formatting | undefined;
  target: Formatting | undefined;
  fixed: readonly string[];
};

/** The patch that turns `live` into `target`, fixed keys left as they are. */
const patchTo = <Formatting extends object>({
  live,
  target,
  fixed,
}: PatchToOptions<Formatting>): FormattingPatch<Formatting> => {
  const patch: FormattingPatch<Formatting> = {};
  for (const key in { ...live, ...target }) {
    if (fixed.includes(key)) continue;
    Reflect.set(
      patch,
      key,
      target === undefined ? null : (Reflect.get(target, key) ?? null),
    );
  }
  return patch;
};

type TableGeometryOperation = SetTablePropsOp | SetRowPropsOp | SetCellPropsOp;

type MatchTableGeometryOperationsResult =
  | {
      status: "matched";
      operations: readonly TableGeometryOperation[];
      /** First revision id a following batch may allocate. */
      nextRevisionId: number;
    }
  /** A paired base cell holds no identified paragraph to address it by. */
  | { status: "unaddressable" };

/**
 * {@link matchTableGeometry} as model operations: the same tables, rows and
 * cells, matched in the same order under the same revision ids, each written
 * as a tracked table, row or cell property operation addressed by a
 * paragraph directly in the paired cell. The operation records the
 * element's own previous property set, which is what a reject restores.
 */
export const matchTableGeometryOperations = ({
  story,
  baseTables,
  targetTables,
  pairings,
  revision,
}: Omit<MatchTableGeometryOptions, "tr"> & {
  story: OpStory;
}): MatchTableGeometryOperationsResult => {
  const targets = planTableGeometry({ baseTables, targetTables, pairings });
  const operations: TableGeometryOperation[] = [];
  let revisionId = revision.idSeed;
  for (const target of targets) {
    if (target.anchorParaId === undefined) return { status: "unaddressable" };
    const address = {
      story,
      blockId: target.anchorParaId,
      revision: {
        id: revisionId,
        author: revision.author,
        date: revision.date,
      },
    };
    operations.push(target.modelOperation(address));
    revisionId += 1;
  }
  return { status: "matched", operations, nextRevisionId: revisionId };
};
