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

export const withLink = (ops: readonly string[], link: string) =>
  ops.concat(link);

export const eachOp = (batch: Batch, seen: string[]) => {
  for (const op of batch.ops) seen.push(op);
  return seen;
};

export const eachBatch = (batches: readonly Batch[]) => {
  const lists: (readonly string[])[] = [];
  for (const { ops } of batches) lists.push(ops);
  return lists;
};
