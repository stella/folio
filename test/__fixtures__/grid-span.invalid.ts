/** Deliberate violation: cell spans read with local defaults. */

type Cell = { formatting?: { gridSpan?: number } };

export const columnsOf = (cells: readonly Cell[]): number =>
  cells.reduce(
    (count, cell) =>
      count + (cell.formatting?.gridSpan ?? 1) + (cell.formatting?.gridSpan || 1),
    0,
  );

export const spanOf = ({ formatting }: Cell): number => {
  const gridSpan = formatting?.gridSpan;
  return gridSpan ?? 1;
};

export const destructuredSpanOf = ({ formatting }: Cell): number => {
  const { gridSpan = 1 } = formatting ?? {};
  return gridSpan;
};

export const renamedSpanOf = ({ formatting }: Cell): number => {
  const { gridSpan: span = 1 } = formatting ?? {};
  return span;
};
