import { nextRevisionId } from "@stll/folio-core/prosemirror/plugins/revisionIds";

import { createNumericIdAllocator } from "../docx/numericIdAllocator";
import { mintRevisionId } from "./plugins/revisionIds";

const shared = createNumericIdAllocator({ space: "revision", firstId: 1 });

let lazy: ReturnType<typeof createNumericIdAllocator> | undefined;
const lazyAllocator = () =>
  (lazy ??= createNumericIdAllocator({ space: "bookmark", firstId: 0 }));

export const ids = (): number[] => [
  mintRevisionId(),
  nextRevisionId(),
  shared.next(),
  lazyAllocator().next(),
];
