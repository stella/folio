import type { TableCellFormatting, TableRowFormatting } from "./formatting";

/** Source tokens describe the old property set and must not survive an authored edit. */
export const authored = <T extends { sourceXml?: string }>(
  formatting: T,
): T => {
  const next = { ...formatting };
  delete next.sourceXml;
  return next;
};

/** A new row or cell can take a neighbour's formatting without claiming its source attributes. */
export const tableFormattingForNewRecord = <
  T extends TableCellFormatting | TableRowFormatting,
>(
  formatting: T,
): Omit<T, "sourceXml" | "preservedAttributes"> => {
  const next = authored(formatting);
  delete next.preservedAttributes;
  return next;
};
