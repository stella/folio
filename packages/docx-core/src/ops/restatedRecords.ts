/**
 * A tracked change a property change's snapshot states a second time, under
 * another id: the record and its copies are one change.
 */

type RevisionRecord = { info: { id: number } };

type RestatedRecords<Own, Earlier> = {
  own: readonly Own[];
  earlier: readonly Earlier[];
  restates: (own: Own, earlier: Earlier) => boolean;
};

/** Select a record and its copies together: deciding one decides all. */
export const selectRestatedRecords = <
  Own extends RevisionRecord,
  Earlier extends RevisionRecord,
>(
  { own, earlier, restates }: RestatedRecords<Own, Earlier>,
  ids: Set<number>,
): void => {
  for (const record of own) {
    const stated = [
      record.info.id,
      ...earlier.flatMap((copy) =>
        restates(record, copy) ? [copy.info.id] : [],
      ),
    ];
    if (stated.length > 1 && stated.some((id) => ids.has(id)))
      for (const id of stated) ids.add(id);
  }
};
