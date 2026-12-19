declare const tableFragmentMeasure: (fragment: unknown, measure: unknown) => unknown;
declare const tablePlacedRowAbove: (measure: unknown, rowIndex: number) => unknown;
declare const fragment: unknown;
declare const measure: unknown;

tablePlacedRowAbove(tableFragmentMeasure(fragment, measure), 1);
