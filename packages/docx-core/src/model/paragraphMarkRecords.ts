/**
 * The tracked changes one paragraph mark states (`w:pPr/w:rPr`), and the one
 * way a list of them becomes the mark.
 */
import type {
  ParagraphMarkChange,
  ParagraphMarkChangeKind,
  ParagraphMarkDeletion,
  ParagraphMarkRecord,
} from "./content";

export type ParagraphMarkSide = "added" | "removed";

/** Whether a record says the break was added or removed. */
export const PARAGRAPH_MARK_SIDES: Readonly<{
  readonly ins: "added";
  readonly moveTo: "added";
  readonly del: "removed";
  readonly moveFrom: "removed";
}> = Object.freeze({
  ins: "added",
  moveTo: "added",
  del: "removed",
  moveFrom: "removed",
} as const satisfies Record<ParagraphMarkChangeKind, ParagraphMarkSide>);

/** One side's records, the one the mark resolves by first. */
type SideRecords = {
  readonly first: ParagraphMarkRecord;
  readonly rest: ParagraphMarkRecord[];
};

const sideRecords = (
  records: readonly ParagraphMarkRecord[],
  side: ParagraphMarkSide,
): SideRecords | undefined => {
  const stated = records.filter(
    ({ kind }) => PARAGRAPH_MARK_SIDES[kind] === side,
  );
  // A moved paragraph's record pairs with its other end, so it leads.
  const first =
    stated.find(({ kind }) => kind === "moveTo" || kind === "moveFrom") ??
    stated.at(0);
  return first === undefined
    ? undefined
    : { first, rest: stated.filter((record) => record !== first) };
};

const alsoRecorded = (
  rest: ParagraphMarkRecord[],
): Pick<ParagraphMarkDeletion, "alsoRecorded"> =>
  rest.length === 0 ? {} : { alsoRecorded: rest };

/**
 * The mark stating `records`: its addition with a later removal beside it, or
 * the removal alone. Several records of one side are one change of the break.
 */
export const paragraphMarkOf = (
  records: readonly ParagraphMarkRecord[],
): ParagraphMarkChange | undefined => {
  const added = sideRecords(records, "added");
  const removed = sideRecords(records, "removed");
  const own = added ?? removed;
  if (own === undefined) return undefined;
  const mark = {
    kind: own.first.kind,
    info: own.first.info,
    ...alsoRecorded(own.rest),
  };
  if (added === undefined || removed === undefined) return mark;
  return {
    ...mark,
    deletion: {
      info: removed.first.info,
      ...(removed.first.kind === "moveFrom"
        ? { kind: "moveFrom" as const }
        : {}),
      ...alsoRecorded(removed.rest),
    },
  };
};

/** The records of a mark's own side, the one it resolves by first. */
export const paragraphMarkOwnRecords = ({
  kind,
  info,
  alsoRecorded: rest = [],
}: ParagraphMarkChange): ParagraphMarkRecord[] => [{ kind, info }, ...rest];

/** The records of the later removal beside an addition. */
export const paragraphMarkDeletionRecords = ({
  deletion,
}: ParagraphMarkChange): ParagraphMarkRecord[] =>
  deletion === undefined
    ? []
    : [
        { kind: deletion.kind ?? "del", info: deletion.info },
        ...(deletion.alsoRecorded ?? []),
      ];

/** Every record a mark states, its own side's first. */
export const paragraphMarkRecords = (
  mark: ParagraphMarkChange,
): ParagraphMarkRecord[] => [
  ...paragraphMarkOwnRecords(mark),
  ...paragraphMarkDeletionRecords(mark),
];
