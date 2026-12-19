declare const tableFragmentMeasure: (fragment: unknown, measure: unknown) => unknown;
declare const tablePlacedCellAbove: (options: {
  measure: unknown;
  rowIndex: number;
  column: number;
}) => unknown;
declare const fragment: unknown;
declare const measure: unknown;

tablePlacedCellAbove({
  measure: tableFragmentMeasure(fragment, measure),
  rowIndex: 1,
  column: 0,
});
