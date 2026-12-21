import { mintBookmarkId } from "@stll/folio-core/docx/bookmarkIds";

import { createNumericIdAllocator } from "../docx/numericIdAllocator";
import { mintRevisionId } from "./plugins/revisionIds";

const shared = createNumericIdAllocator({ space: "revision", firstId: 1 });

let lazy: ReturnType<typeof createNumericIdAllocator> | undefined;
const lazyAllocator = () =>
  (lazy ??= createNumericIdAllocator({ space: "bookmark", firstId: 0 }));

export const ids = (): number[] => [
  mintRevisionId(),
  mintBookmarkId(),
  shared.next(),
  lazyAllocator().next(),
];
