type Batch = { ops: readonly string[] };
type Session = { onCommitted: (listener: (batch: Batch) => void) => void };

export const collected = (session: Session) => {
  const batches: (readonly string[])[] = [];
  session.onCommitted(({ ops }) => batches.push(ops));
  return batches;
};

export const withLink = (ops: readonly string[], link: string) => [
  ...ops,
  link,
];
