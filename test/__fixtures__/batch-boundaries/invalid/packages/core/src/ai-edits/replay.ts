type Batch = { ops: readonly string[] };
type Session = { onCommitted: (listener: (batch: Batch) => void) => void };

export const collected = (session: Session) => {
  const operations: string[] = [];
  session.onCommitted(({ ops }) => operations.push(...ops));
  return operations;
};

export const joined = (batches: readonly Batch[]) =>
  batches.flatMap(({ ops }) => ops);
