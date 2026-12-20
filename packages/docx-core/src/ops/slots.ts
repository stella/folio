/**
 * The ids records carry of their own.
 *
 * A run with a tracked property change (`w:rPrChange`), a tracked insertion,
 * deletion or move, a content control with a `w:id`, and a paragraph with a
 * tracked property or mark change are identified records. Each id is a slot:
 * its space (revision or content control) and its value, listed in a fixed
 * order per record so two records with the same fields list the same slots.
 */

import type {
  Paragraph,
  ParagraphMarkRecord,
  ParagraphPropertyChange,
  RunPropertyChange,
} from "../model/document";
import { paragraphMarkRecords } from "../model/paragraphMarkRecords";
import { IDENTITY_SPACES, type IdentitySlot } from "./ids";
import type { InlineNode } from "./leaves";

type IdentifiedRecord = Paragraph | InlineNode;

const revision = (id: number): IdentitySlot => ({
  space: IDENTITY_SPACES.REVISION,
  id,
});

/** The ids a record carries itself, in a fixed order; its children's are their own. */
export const identitySlots = (record: IdentifiedRecord): IdentitySlot[] => {
  switch (record.type) {
    case "paragraph": {
      const out = (record.propertyChanges ?? []).map((change) =>
        revision(change.info.id),
      );
      if (record.pPrMark !== undefined)
        for (const { info } of paragraphMarkRecords(record.pPrMark))
          out.push(revision(info.id));
      if (record.markPropertyChange !== undefined)
        out.push(
          revision(record.markPropertyChange.info.id),
          ...(record.markPropertyChange.previousMarkRecords ?? []).map(
            ({ info }) => revision(info.id),
          ),
        );
      return out;
    }
    case "run":
      return (record.propertyChanges ?? []).map((change) =>
        revision(change.info.id),
      );
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return [revision(record.info.id)];
    case "inlineSdt":
      return record.properties.id === undefined
        ? []
        : [{ space: IDENTITY_SPACES.CONTROL, id: record.properties.id }];
    default:
      return [];
  }
};

const withRunChangeIds = (
  changes: readonly RunPropertyChange[],
  ids: readonly number[],
): RunPropertyChange[] => {
  const out: RunPropertyChange[] = [];
  for (const [index, change] of changes.entries()) {
    out.push({
      ...change,
      info: { ...change.info, id: ids[index] ?? change.info.id },
    });
  }
  return out;
};

const withParagraphChangeIds = (
  changes: readonly ParagraphPropertyChange[],
  ids: readonly number[],
): ParagraphPropertyChange[] => {
  const out: ParagraphPropertyChange[] = [];
  for (const [index, change] of changes.entries()) {
    out.push({
      ...change,
      info: { ...change.info, id: ids[index] ?? change.info.id },
    });
  }
  return out;
};

/** The same inline record carrying other ids, slot for slot. */
export const withInlineIdentity = (
  node: InlineNode,
  ids: readonly number[],
): InlineNode => {
  switch (node.type) {
    case "run":
      return node.propertyChanges === undefined
        ? node
        : {
            ...node,
            propertyChanges: withRunChangeIds(node.propertyChanges, ids),
          };
    case "insertion":
    case "deletion":
    case "moveFrom":
    case "moveTo":
      return { ...node, info: { ...node.info, id: ids[0] ?? node.info.id } };
    case "inlineSdt":
      return node.properties.id === undefined
        ? node
        : {
            ...node,
            properties: {
              ...node.properties,
              id: ids[0] ?? node.properties.id,
            },
          };
    default:
      return node;
  }
};

/** A mark's records carrying the ids that start at `from`. */
const withMarkRecordIds = (
  records: readonly ParagraphMarkRecord[],
  ids: readonly number[],
  from: number,
): ParagraphMarkRecord[] =>
  records.map(({ kind, info }, index) => ({
    kind,
    info: Object.assign({}, info, { id: ids[from + index] ?? info.id }),
  }));

/** The same paragraph carrying other ids on its own tracked changes, slot for slot. */
export const withParagraphIdentity = (
  paragraph: Paragraph,
  ids: readonly number[],
): Paragraph => {
  const next: Paragraph = { ...paragraph };
  const changes = paragraph.propertyChanges;
  if (changes !== undefined) {
    next.propertyChanges = withParagraphChangeIds(changes, ids);
  }
  if (paragraph.pPrMark !== undefined) {
    const at = changes?.length ?? 0;
    const { deletion, alsoRecorded } = paragraph.pPrMark;
    const deletionAt = at + 1 + (alsoRecorded?.length ?? 0);
    next.pPrMark = {
      ...paragraph.pPrMark,
      info: {
        ...paragraph.pPrMark.info,
        id: ids[at] ?? paragraph.pPrMark.info.id,
      },
      ...(alsoRecorded === undefined
        ? {}
        : { alsoRecorded: withMarkRecordIds(alsoRecorded, ids, at + 1) }),
      ...(deletion === undefined
        ? {}
        : {
            deletion: {
              ...deletion,
              info: {
                ...deletion.info,
                id: ids[deletionAt] ?? deletion.info.id,
              },
              ...(deletion.alsoRecorded === undefined
                ? {}
                : {
                    alsoRecorded: withMarkRecordIds(
                      deletion.alsoRecorded,
                      ids,
                      deletionAt + 1,
                    ),
                  }),
            },
          }),
    };
  }
  if (paragraph.markPropertyChange !== undefined) {
    const change = paragraph.markPropertyChange;
    const at =
      (changes?.length ?? 0) +
      (paragraph.pPrMark === undefined
        ? 0
        : paragraphMarkRecords(paragraph.pPrMark).length);
    next.markPropertyChange = {
      ...change,
      info: { ...change.info, id: ids[at] ?? change.info.id },
      ...(change.previousMarkRecords === undefined
        ? {}
        : {
            previousMarkRecords: withMarkRecordIds(
              change.previousMarkRecords,
              ids,
              at + 1,
            ),
          }),
    };
  }
  return next;
};

/** A record with every id it carries set to zero: the form two records are compared in. */
export const maskIdentity = (node: InlineNode): InlineNode => {
  const slots = identitySlots(node);
  return slots.length === 0
    ? node
    : withInlineIdentity(
        node,
        slots.map(() => 0),
      );
};
