type Batch = { ops: readonly string[]; inverse: readonly string[] };

export const inverseRun = (batches: readonly Batch[]) =>
  batches.toReversed().flatMap(({ inverse }) => inverse);

export const opsLists = (batches: readonly Batch[]) =>
  batches.map(({ ops }) => ops);

export const withOps = (batch: Batch, ops: readonly string[]) => ({
  ...batch,
  ops,
});

export const kinds = (batches: readonly Batch[]) =>
  batches.flatMap(({ ops }) => ops.map((op) => op.length));
