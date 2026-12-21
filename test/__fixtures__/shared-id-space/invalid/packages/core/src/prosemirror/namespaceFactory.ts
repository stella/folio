import * as allocators from "../docx/numericIdAllocator";

const ids = allocators.createNumericIdAllocator({
  space: "revision",
  firstId: 1,
});

export const nextId = (): number => ids.next();
