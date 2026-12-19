import { panic } from "better-result";

/** The item a fixture expects at `index` (negative counts from the end); a missing one fails the test. */
export const itemAt = <Item>(items: readonly Item[], index: number) =>
  // oxlint-disable-next-line folio-item-at/no-inline-item-at -- the helper spells out the read it replaces
  items.at(index) ??
  panic(
    `Expected an item at index ${String(index)} of ${String(items.length)}.`,
  );
