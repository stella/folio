import type { TableRowFormatting } from "../types/document";
import type { DeepReadonly } from "../types/documentModel";

type RowStyle = DeepReadonly<TableRowFormatting>;

/** A new trHeight replaces the entire declaration, including an omitted hRule. */
export function mergeTableRowFormatting(
  base: TableRowFormatting | undefined,
  override: TableRowFormatting | undefined,
): TableRowFormatting | undefined;
export function mergeTableRowFormatting(
  base: RowStyle | undefined,
  override: RowStyle | undefined,
): RowStyle | undefined;
export function mergeTableRowFormatting(
  base: RowStyle | undefined,
  override: RowStyle | undefined,
): RowStyle | undefined {
  if (!base && !override) return undefined;
  const merged = { ...base, ...override };
  if (override?.height && !override.heightRule) delete merged.heightRule;
  return merged;
}
