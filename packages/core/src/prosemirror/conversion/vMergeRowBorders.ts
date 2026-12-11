import type { Node as PMNode } from "prosemirror-model";

import type { TableCellBorders } from "../../types/document";
import type { DeepReadonly } from "../../types/documentModel";

export type ResolvedVMergeRowBorders = readonly (
  DeepReadonly<TableCellBorders> | undefined
)[];

/**
 * Per-member-row resolved borders for vertically merged (`w:vMerge`) table cell
 * nodes. Stored out-of-band so the ProseMirror schema and serialized node JSON
 * remain unchanged.
 */
const resolvedVMergeRowBordersByCell = new WeakMap<
  PMNode,
  ResolvedVMergeRowBorders
>();

export const setResolvedVMergeRowBorders = (
  cellNode: PMNode,
  rowBorders: ResolvedVMergeRowBorders,
): void => {
  resolvedVMergeRowBordersByCell.set(cellNode, rowBorders);
};

export const getResolvedVMergeRowBorders = (
  cellNode: PMNode,
): ResolvedVMergeRowBorders | undefined =>
  resolvedVMergeRowBordersByCell.get(cellNode);
