/**
 * The drops the PDF export audit is expected to find, from
 * `corpus/expected-pdf-drops.json`.
 *
 * The audit fails on a drop the list does not name, and on a listed one that
 * is gone, so the list only shrinks. Each entry is one drop of one item in one
 * pinned file; its reason is a decision a person makes, so nothing writes the
 * list.
 */

import path from "node:path";
import { z } from "zod";

import { PDF_ITEM_KINDS } from "./corpus-invariants/pdf-export";
import { CORPUS_DIRECTORY } from "./corpus-manifest";

const expectedDrop = z.strictObject({
  /** The file's name, for the reader: the hash says which file it is. */
  document: z.string().min(1),
  sha256: z.string().regex(/^[a-f0-9]{64}$/u),
  /** 1-based, as the audit prints it. */
  page: z.int().positive(),
  kind: z.enum(PDF_ITEM_KINDS),
  /** What the audit prints, up to where in the document the item stands. */
  item: z.string().min(1),
  reason: z.string().min(1),
});
export const expectedPdfDrops = z.strictObject({
  schemaVersion: z.literal(1),
  drops: z.array(expectedDrop),
});
export type ExpectedPdfDrop = z.output<typeof expectedDrop>;

export const loadExpectedPdfDrops = async (): Promise<ExpectedPdfDrop[]> =>
  expectedPdfDrops.parse(
    await Bun.file(
      path.join(CORPUS_DIRECTORY, "expected-pdf-drops.json"),
    ).json(),
  ).drops;

type DropIdentity = Pick<ExpectedPdfDrop, "sha256" | "page" | "kind" | "item">;

/** Where an item stands moves with every change to the document model. */
const POSITION = / in block \S+(?:, model \d+-\d+)?$/u;
const keyOf = ({ sha256, page, kind, item }: DropIdentity): string =>
  JSON.stringify([sha256, page, kind, item.replace(POSITION, "")]);

type PartitionOptions<Drop> = {
  drops: readonly Drop[];
  expected: readonly ExpectedPdfDrop[];
  /** The SHA-256 of every file this run exported, or declined to. */
  checked: ReadonlySet<string>;
};

/** Each entry answers for one drop: a second one of the same item is new. */
export const partitionPdfDrops = <Drop extends DropIdentity>({
  drops,
  expected,
  checked,
}: PartitionOptions<Drop>): {
  unexpected: Drop[];
  expected: Drop[];
  /** Listed drops of a checked file that the audit no longer finds. */
  gone: ExpectedPdfDrop[];
} => {
  const open = new Map<string, ExpectedPdfDrop[]>();
  for (const entry of expected) {
    const key = keyOf(entry);
    open.set(key, [...(open.get(key) ?? []), entry]);
  }
  const unexpected: Drop[] = [];
  const found: Drop[] = [];
  for (const drop of drops)
    (open.get(keyOf(drop))?.pop() === undefined ? unexpected : found).push(
      drop,
    );
  return {
    unexpected,
    expected: found,
    gone: [...open.values()].flat().filter(({ sha256 }) => checked.has(sha256)),
  };
};
