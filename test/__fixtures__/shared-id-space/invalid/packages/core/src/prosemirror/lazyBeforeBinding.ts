import { createNumericIdAllocator } from "../docx/numericIdAllocator";

// The getter comes before the binding it fills.
const lazyAllocator = () =>
  (lazy ??= createNumericIdAllocator({ space: "bookmark", firstId: 0 }));

let lazy: ReturnType<typeof createNumericIdAllocator> | undefined;

export const nextId = (): number => lazyAllocator().next();
