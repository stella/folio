// Fixture for `folio-item-at/no-inline-item-at`. The helper, a plain read, a
// default value and a spread of indexes (which `itemAt` cannot take) pass.

import { panic } from "better-result";

import { itemAt } from "../itemAt";

export const first = (list: readonly string[]) => itemAt(list, 0);

export const maybeFirst = (list: readonly string[]) => list.at(0);

export const firstOrEmpty = (list: readonly string[]) => list.at(0) ?? "";

export const spreadIndex = (list: readonly string[], indexes: [number]) =>
  list.at(...indexes) ?? panic("The list has the item.");
