type Batch = { ops: readonly string[]; inverse: readonly string[] };

export const flatMapped = (batches: readonly Batch[]) =>
  batches.flatMap(({ ops }) => ops);

export const flatMappedByMember = (batches: readonly Batch[]) =>
  batches.flatMap((batch) => batch.ops);

export const spread = (first: Batch, second: Batch) => [
  ...first.ops,
  ...second.ops,
];

export const concatenated = (first: Batch, second: Batch) =>
  first.ops.concat(second.ops);

export const reduced = (batches: readonly Batch[]) =>
  batches.reduce<readonly string[]>((all, batch) => all.concat(batch.ops), []);

export const flattened = (batches: readonly Batch[]) =>
  batches.map((batch) => batch.ops).flat();

export const flatMappedInBlock = (batches: readonly Batch[]) =>
  batches.flatMap((batch) => {
    return batch.ops;
  });

export const flatMappedByFunction = (batches: readonly Batch[]) =>
  batches.flatMap(function (batch) {
    return batch.ops;
  });

export const flatMappedWithDefault = (
  batches: readonly { ops?: readonly string[] }[],
) => batches.flatMap((batch) => batch.ops ?? []);

export const flatMappedRenamed = (batches: readonly Batch[]) =>
  batches.flatMap(({ ops: list }) => list);

export const pushedDestructured = (batches: readonly Batch[]) => {
  const out: string[] = [];
  for (const { ops } of batches) out.push(...ops);
  return out;
};

export const pushedByMember = (batches: readonly Batch[]) => {
  const out: string[] = [];
  for (const batch of batches) out.push(...batch.ops);
  return out;
};

export const pushedOneByOne = (batches: readonly Batch[]) => {
  const out: string[] = [];
  for (const batch of batches) for (const op of batch.ops) out.push(op);
  return out;
};
