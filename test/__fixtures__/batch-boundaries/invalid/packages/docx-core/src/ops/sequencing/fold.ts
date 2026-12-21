type Batch = { ops: readonly string[]; inverse: readonly string[] };

export const flatMapped = (batches: readonly Batch[]) =>
  batches.flatMap(({ ops }) => ops);

export const flatMappedByMember = (batches: readonly Batch[]) =>
  batches.flatMap((batch) => batch.ops);

export const spread = (first: Batch, second: Batch) => [
  ...first.ops,
  ...second.ops,
];
