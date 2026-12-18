// Fixture for `folio-item-at/no-inline-item-at`. The helper, a plain read and
// a default value are the accepted spellings.

import { itemAt } from "../itemAt";

export const first = (list: readonly string[]) => itemAt(list, 0);

export const maybeFirst = (list: readonly string[]) => list.at(0);

export const firstOrEmpty = (list: readonly string[]) => list.at(0) ?? "";
