// Fixture for `folio-item-at/no-inline-item-at`. The rule must flag every
// `list.at(index) ?? panic(...)` read.

import { panic } from "better-result";

type Row = { readonly cells: readonly string[] };

export const first = (list: readonly string[]) =>
  list.at(0) ?? panic("The list has a first item.");

export const last = (list: readonly string[]) =>
  list.at(-1) ?? panic("The list has a last item.");

export const computedIndex = (list: readonly string[], index: number) =>
  list.at(index) ?? panic("The list has the item.");

export const optionalLink = (rows: readonly Row[]) =>
  rows.at(0)?.cells.at(0) ?? panic("The first row has a first cell.");

export const computedMethod = (list: readonly string[]) =>
  list["at"](0) ?? panic("The list has a first item.");

export const parenthesizedMethod = (list: readonly string[]) =>
  (list.at)(0) ?? panic("The list has a first item.");
